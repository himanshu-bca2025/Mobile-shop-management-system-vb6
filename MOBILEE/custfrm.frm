VERSION 5.00
Begin VB.Form custfrm 
   Caption         =   "Form1"
   ClientHeight    =   10185
   ClientLeft      =   225
   ClientTop       =   555
   ClientWidth     =   20250
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   10185
   ScaleWidth      =   20250
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      Height          =   15615
      Left            =   0
      ScaleHeight     =   15555
      ScaleWidth      =   28515
      TabIndex        =   0
      Top             =   0
      Width           =   28575
      Begin VB.Frame Frame1 
         BackColor       =   &H0080FFFF&
         Height          =   6615
         Left            =   2400
         TabIndex        =   2
         Top             =   1560
         Width           =   17895
         Begin VB.TextBox Text5 
            Appearance      =   0  'Flat
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   5880
            TabIndex        =   24
            Top             =   3960
            Width           =   3015
         End
         Begin VB.TextBox Text7 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   5880
            TabIndex        =   23
            Top             =   5520
            Width           =   3375
         End
         Begin VB.TextBox Text4 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   525
            Left            =   5880
            TabIndex        =   22
            Top             =   3240
            Width           =   2295
         End
         Begin VB.ComboBox Combo1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   5880
            TabIndex        =   21
            Text            =   "Combo1"
            Top             =   3240
            Width           =   1935
         End
         Begin VB.TextBox Text6 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   5880
            TabIndex        =   20
            Top             =   4800
            Width           =   3375
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H0080FFFF&
            Caption         =   "Search"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   18
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   3855
            Left            =   14400
            TabIndex        =   15
            Top             =   1080
            Width           =   3135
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
               Height          =   495
               Left            =   240
               TabIndex        =   25
               Text            =   "Combo2"
               Top             =   1080
               Width           =   1815
            End
            Begin VB.Label Label6 
               BackStyle       =   0  'Transparent
               Caption         =   "Customer Id"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   240
               TabIndex        =   16
               Top             =   600
               Width           =   2175
            End
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H0080FFFF&
            Height          =   4695
            Left            =   10080
            TabIndex        =   10
            Top             =   1080
            Width           =   3975
            Begin VB.CommandButton Command5 
               Caption         =   "Close"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   720
               TabIndex        =   26
               Top             =   3840
               Width           =   2535
            End
            Begin VB.CommandButton Command4 
               Caption         =   "Update"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   720
               TabIndex        =   14
               Top             =   3000
               Width           =   2535
            End
            Begin VB.CommandButton Command3 
               Caption         =   "Delete"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   720
               TabIndex        =   13
               Top             =   2160
               Width           =   2535
            End
            Begin VB.CommandButton Command2 
               Caption         =   "Save"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   720
               TabIndex        =   12
               Top             =   1320
               Width           =   2535
            End
            Begin VB.CommandButton Command1 
               Caption         =   "Add New"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   615
               Left            =   720
               TabIndex        =   11
               Top             =   480
               Width           =   2535
            End
         End
         Begin VB.TextBox Text3 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   5880
            TabIndex        =   9
            Top             =   2520
            Width           =   3375
         End
         Begin VB.TextBox Text2 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   5880
            TabIndex        =   8
            Top             =   1800
            Width           =   3375
         End
         Begin VB.TextBox Text1 
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   13.5
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   5880
            TabIndex        =   7
            Top             =   1080
            Width           =   3375
         End
         Begin VB.Label Label9 
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Phno"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   1440
            TabIndex        =   19
            Top             =   4080
            Width           =   2775
         End
         Begin VB.Label Label8 
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Adhrno"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   1440
            TabIndex        =   18
            Top             =   4920
            Width           =   2775
         End
         Begin VB.Label Label7 
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Email"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   1440
            TabIndex        =   17
            Top             =   5640
            Width           =   2775
         End
         Begin VB.Label Label5 
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Gender"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   1440
            TabIndex        =   6
            Top             =   3360
            Width           =   2775
         End
         Begin VB.Label Label4 
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Address"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   1440
            TabIndex        =   5
            Top             =   2640
            Width           =   2775
         End
         Begin VB.Label Label3 
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Name"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   495
            Left            =   1440
            TabIndex        =   4
            Top             =   1920
            Width           =   2775
         End
         Begin VB.Label Label2 
            BackStyle       =   0  'Transparent
            Caption         =   "Customer Id"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   1560
            TabIndex        =   3
            Top             =   1200
            Width           =   2775
         End
      End
      Begin VB.Label label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CUSTOMER DETAILS"
         BeginProperty Font 
            Name            =   "Palatino Linotype"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   660
         Left            =   9240
         TabIndex        =   1
         Top             =   600
         Width           =   5115
      End
   End
End
Attribute VB_Name = "custfrm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Command1_Click()
Text4.Visible = False
Dim CUS As String
SQL = "select max(to_number(SUBSTR(CUST_ID,6,LENGTH(CUST_ID))))from CUSTOMER"
Set R = C.Execute(SQL)
If IsNull(R.Fields(0)) Then
Text1.Text = "CUS" & "00" & 1
Else
Text1.Text = "CUS" & "00" & R.Fields(0) + 1
Combo1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text5.Text = ""
Text6.Text = ""
Text7.Text = ""
End If
Text2.SetFocus
End Sub

Private Sub Command2_Click()
SQL = "insert into customer values('" + Text1.Text + "','" + Text2.Text + "','" + Text3.Text + "','" + Combo1.Text + "'," + Text5.Text + "," + Text6.Text + ",'" + Text7.Text + "')"
Set R = C.Execute(SQL)
MsgBox "record saved"
Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text5.Text = ""
Text6.Text = ""
Text7.Text = ""
Combo1.Text = ""
Command1.SetFocus
End Sub

Private Sub Command3_Click()
SQL = "DELETE FROM CUSTOMER WHERE CUST_ID='" + Combo2.Text + "'"
Set R = C.Execute(SQL)
MsgBox "RECORD DELETED"
Combo2.RemoveItem Combo2.ListIndex

Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text5.Text = ""
Text6.Text = ""
Text7.Text = ""
Combo2.SetFocus
End Sub

Private Sub Command4_Click()
SQL = " UPDATE CUSTOMER SET CUST_NM='" + Text2.Text + "',CUST_ADDR='" + Text3.Text + "',gender ='" + Text4.Text + "',phno=" + Text5.Text + ",ADHARNO=" + Text6.Text + ",email='" + Text7.Text + "' WHERE CUST_ID='" + Combo2.Text + "'"
Set R = C.Execute(SQL)
MsgBox "RECORD UPDATED"
Text1.Text = ""
Text2.Text = ""
Text3.Text = ""
Text4.Text = ""
Text5.Text = ""
Text6.Text = ""
Text7.Text = ""
Combo2.SetFocus

End Sub

Private Sub Command5_Click()
RS = MsgBox("DO YOU WANT TO EXIT", vbInformation + vbYesNo, "FOR CLOSE")
If RS = vbYes Then
Unload Me
End If
End Sub

Private Sub Form_Load()
Text4.Visible = False
CONN
Combo1.AddItem "Male"
Combo1.AddItem "Female"
SQL = "select cust_id from customer"
Set R = C.Execute(SQL)
Do While Not R.EOF
Combo2.AddItem R.Fields(0)
R.MoveNext
Loop
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Text2.Text = UCase(Text2.Text)
Text3.SetFocus
End If
End Sub
Private Sub Text3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Text3.Text = UCase(Text3.Text)
Combo1.SetFocus
End If
End Sub
Private Sub COMBO1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Text5.SetFocus
End If
End Sub
Private Sub Text5_KeyPress(KeyAscii As Integer)
Text5.MaxLength = 10
If KeyAscii = 13 Then
Text6.SetFocus
End If
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)
Text6.MaxLength = 12
If KeyAscii = 13 Then
Text7.SetFocus
End If
End Sub
Private Sub Text7_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Command2.SetFocus
End If
End Sub
Private Sub Text6_LostFocus()
If Len(Text6.Text) <> 12 Then
MsgBox "ENTER 1 TO 12 DIGIT"
End If
End Sub
Private Sub Text5_LostFocus()
If Len(Text5.Text) <> 10 Then
MsgBox "ENTER 1 TO 10 DIGIT"
End If
End Sub

Private Sub combo2_click()
Text4.Visible = True
SQL = "select * from customer where cust_id='" + Combo2.Text + "'"
Set R = C.Execute(SQL)
Text1.Text = R.Fields(0)
Text2.Text = R.Fields(1)
Text3.Text = R.Fields(2)
Text4.Text = R.Fields(3)
Text5.Text = R.Fields(4)
Text6.Text = R.Fields(5)
Text7.Text = R.Fields(6)

End Sub

