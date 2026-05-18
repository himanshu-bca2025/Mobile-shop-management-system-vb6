VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.ocx"
Begin VB.Form splash 
   BorderStyle     =   0  'None
   Caption         =   "Splash screen"
   ClientHeight    =   8610
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12510
   LinkTopic       =   "Form1"
   ScaleHeight     =   8610
   ScaleWidth      =   12510
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ProgressBar ProgressBar1 
      Height          =   495
      Left            =   2760
      TabIndex        =   1
      Top             =   6570
      Width           =   6855
      _ExtentX        =   12091
      _ExtentY        =   873
      _Version        =   393216
      Appearance      =   0
   End
   Begin VB.Timer Timer1 
      Interval        =   50
      Left            =   8640
      Top             =   6580
   End
   Begin VB.Label lblLoading 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   2760
      TabIndex        =   0
      Top             =   7200
      Width           =   6885
   End
   Begin VB.Image Image1 
      Height          =   8775
      Left            =   -120
      Picture         =   "splash.frx":0000
      Stretch         =   -1  'True
      Top             =   -120
      Width           =   12615
   End
End
Attribute VB_Name = "splash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim loadValue As Integer


Private Sub Form_Load()
    lblLoading.Caption = ""
    
    lblLoading.Width = ProgressBar1.Width
    lblLoading.Left = ProgressBar1.Left
    lblLoading.Alignment = 2
    
    Timer1.Enabled = True
End Sub

Private Sub Timer1_Timer()

    loadValue = loadValue + 2

    If loadValue <= 100 Then
        ProgressBar1.Value = loadValue
        
        Dim dots As String
        dots = String((loadValue Mod 3) + 1, ".")
        
        lblLoading.Caption = "Loading" & dots & " " & loadValue & "%"
    End If

    If loadValue >= 100 Then
        Timer1.Enabled = False
        LOGIN_USER.Show
        Unload Me
    End If

End Sub
