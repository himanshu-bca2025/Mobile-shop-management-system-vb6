VERSION 5.00
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H8000000C&
   Caption         =   "MOBILE SHOP MANAGEMENT SYSTEM"
   ClientHeight    =   8070
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   13185
   LinkTopic       =   "MDIForm1"
   Picture         =   "MDIForm1.frx":0000
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Menu mnumaster 
      Caption         =   "MASTER"
      Begin VB.Menu mnuemployee 
         Caption         =   "Employee  Detail"
      End
      Begin VB.Menu mnusupplier 
         Caption         =   "Supplier Detail"
      End
      Begin VB.Menu mnucustomer 
         Caption         =   "Customer Detail"
      End
   End
   Begin VB.Menu mnuproduct 
      Caption         =   "PRODUCT"
      Begin VB.Menu mnuproductdetail 
         Caption         =   "Product Detail"
      End
      Begin VB.Menu mnucompany 
         Caption         =   "Company Detail"
      End
   End
   Begin VB.Menu mnutransaction 
      Caption         =   "TRANSACTION"
      Begin VB.Menu mnupurchase 
         Caption         =   "Purchase Detail"
      End
      Begin VB.Menu mnusale 
         Caption         =   "Sale Detail"
      End
   End
   Begin VB.Menu mnustock 
      Caption         =   "STOCK"
   End
   Begin VB.Menu mnulogout 
      Caption         =   "LOGOUT"
      Begin VB.Menu mnuexit 
         Caption         =   "Exit"
      End
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub mnucompany_Click()
COMP_MODEL.Show
End Sub

Private Sub mnucustomer_Click()
custfrm.Show
End Sub

Private Sub mnuemployee_Click()
EMP_ENTRY.Show
End Sub

Private Sub mnuexit_Click()
Unload Me
End Sub

Private Sub mnuproduct_Click()
PRODUCT_MSTR.Show
End Sub

Private Sub mnupurchase_Click()
PRO_ORDER.Show
End Sub

Private Sub mnusale_Click()
PROD_SALE.Show
End Sub

Private Sub mnustock_Click()
Stock.Show
End Sub

Private Sub mnusupplier_Click()
SUPDETAIL.Show
End Sub
