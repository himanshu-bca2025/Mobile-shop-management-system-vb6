VERSION 5.00
Begin VB.Form LOGIN_USER 
   Caption         =   "USER LOGIN"
   ClientHeight    =   7335
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   10575
   LinkTopic       =   "Form1"
   ScaleHeight     =   7335
   ScaleWidth      =   10575
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox Option1 
      Caption         =   "Check1"
      Height          =   255
      Left            =   3000
      TabIndex        =   1
      Top             =   3980
      Width           =   240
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
      Height          =   375
      Left            =   4180
      TabIndex        =   2
      Top             =   3375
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
      Height          =   375
      Left            =   4180
      TabIndex        =   0
      Top             =   2845
      Width           =   3135
   End
   Begin VB.Image Image4 
      Height          =   615
      Left            =   5040
      Top             =   4560
      Width           =   2295
   End
   Begin VB.Image Image3 
      Height          =   615
      Left            =   3000
      Top             =   4560
      Width           =   1935
   End
   Begin VB.Image Image2 
      Height          =   375
      Left            =   5520
      Top             =   3960
      Width           =   1815
   End
   Begin VB.Image Image1 
      Height          =   7335
      Left            =   0
      Picture         =   "add_form.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   10575
   End
End
Attribute VB_Name = "LOGIN_USER"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()

    ' DB connect
    CONN

    ' Clear fields
    Text1.Text = ""
    Text2.Text = ""
    
    ' Password hide
    Text2.PasswordChar = "*"

End Sub
Private Sub Text1_KeyPress(KeyAscii As Integer)

    ' Enter key = 13
    If KeyAscii = 13 Then
        Text2.SetFocus
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call image3_Click   ' Login button trigger
    End If

End Sub
' =========================
' SHOW PASSWORD (Option1)
' =========================
Private Sub Option1_Click()

    If Option1.Value = 1 Then
        Text2.PasswordChar = ""
    Else
        Text2.PasswordChar = "*"
    End If

End Sub


' =========================
' LOGIN BUTTON (Image3)
' =========================
Private Sub image3_Click()

    ' Validation
    If Text1.Text = "" Or Text2.Text = "" Then
        MsgBox "Enter Username and Password", vbExclamation
        Exit Sub
    End If

    ' Check user
    SQL = "SELECT * FROM NEWUSER WHERE USERNAME='" & Text1.Text & "' AND PASSWORD='" & Text2.Text & "'"
    R.Open SQL, C, adOpenKeyset, adLockOptimistic

    If Not R.EOF Then
        MsgBox "Login Successful!", vbInformation, "Login Status"
        
        R.Close
        
        ' Open MDI Form
        MDIForm1.Show
        Me.Hide
        
    Else
        MsgBox "Invalid Username or Password", vbCritical
        R.Close
    End If

End Sub


' =========================
' CREATE NEW USER (Image4)
' =========================
Private Sub image4_Click()

    NEW_USER.Show

End Sub


' =========================
' FORGOT PASSWORD (Image2)
' =========================
Private Sub image2_Click()

    Dim dobInput As String

    ' Username check first
    If Text1.Text = "" Then
        MsgBox "Enter Username first", vbExclamation
        Exit Sub
    End If

    ' Ask DOB
    dobInput = InputBox("Enter your Date of Birth (DD-MM-YYYY)", "Verify DOB")

    If dobInput = "" Then Exit Sub

    ' Check DOB with DB
    SQL = "SELECT PASSWORD FROM NEWUSER WHERE USERNAME='" & Text1.Text & _
          "' AND DOB = TO_DATE('" & dobInput & "','DD-MM-YYYY')"

    R.Open SQL, C, adOpenKeyset, adLockOptimistic

    If Not R.EOF Then
        MsgBox "Your Password is: " & R.Fields("PASSWORD").Value, vbInformation
    Else
        MsgBox "Invalid DOB or Username", vbCritical
    End If

    R.Close

End Sub

