VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.MDIForm frmmainmenu 
   BackColor       =   &H00FFFFFF&
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - Main Menu"
   ClientHeight    =   8130
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   15120
   LinkTopic       =   "MDIForm1"
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   495
      Left            =   0
      TabIndex        =   0
      Top             =   7635
      Width           =   15120
      _ExtentX        =   26670
      _ExtentY        =   873
      Style           =   1
      SimpleText      =   "INVENTORY SYSTEM BY IRINE     -     VERSION 1.2     -     2013"
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Menu master_data 
      Caption         =   "Master Data"
      Index           =   0
      Begin VB.Menu parts 
         Caption         =   "Parts"
         Index           =   1
      End
      Begin VB.Menu user 
         Caption         =   "User"
         Index           =   2
      End
   End
   Begin VB.Menu transaction 
      Caption         =   "Transaction"
      Index           =   3
      Begin VB.Menu bookin 
         Caption         =   "Book In"
         Index           =   4
      End
      Begin VB.Menu bookout 
         Caption         =   "Book Out"
         Index           =   5
      End
      Begin VB.Menu returnparts 
         Caption         =   "Return Parts"
         Index           =   6
      End
   End
   Begin VB.Menu salescontract 
      Caption         =   "Sales Contract"
      Index           =   7
   End
   Begin VB.Menu reports 
      Caption         =   "Reports"
      Index           =   8
   End
   Begin VB.Menu reserved_parts 
      Caption         =   "Reserved Parts"
      Index           =   9
   End
   Begin VB.Menu exit 
      Caption         =   "Exit"
      Index           =   10
   End
End
Attribute VB_Name = "frmmainmenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub bookin_Click(Index As Integer)
    frmbookin.Show
    'frmbookin.Left = 0
    'frmbookin.Top = 0
End Sub

Private Sub bookout_Click(Index As Integer)
    frmbookout.Show
    'frmbookout.Left = 0
    'frmbookout.Top = 0
End Sub

Private Sub customer_Click(Index As Integer)
    frmcustomer.Show
End Sub

Private Sub exit_Click(Index As Integer)
    Unload Me
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
    frmlogin.Show
End Sub

Private Sub parts_Click(Index As Integer)
    frmparts.Show
    If Mid(frmmainmenu.Caption, 49, 5) = "GUEST" Then
        frmparts.cmddelete.Enabled = False
        frmparts.cmdnew.Enabled = False
        frmparts.cmdedit.Enabled = False
        
            
    End If
End Sub

Private Sub reports_Click(Index As Integer)
    frmreport.Show
    frmreport.Height = 2415
    frmreport.Left = 0
    frmreport.Top = 0
    If Mid(frmmainmenu.Caption, 49, 5) = "USER_" Then
        frmreport.cmbsource.List(0) = "Parts"
        frmreport.cmbsource.List(1) = "Book In"
        frmreport.cmbsource.List(2) = "Book Out"
        frmreport.cmbsource.List(3) = "Return Parts"
        frmreport.cmbsource.List(4) = ""
    End If
End Sub

Private Sub reserved_parts_Click(Index As Integer)
    frmreservedparts.Show
    'frmreservedparts.Left = 0
    'frmreservedparts.Top = 0
End Sub

Private Sub returnparts_Click(Index As Integer)
    frmreturnparts.Show
    'frmreturnparts.Left = 0
    'frmreturnparts.Top = 0
End Sub

Private Sub supplier_Click(Index As Integer)
    frmsupplier.Show
End Sub

Private Sub salescontract_Click(Index As Integer)
    frmsalescontract.Show
    'frmsalescontract.Left = 0
    'frmsalescontract.Top = 0
End Sub

Private Sub user_Click(Index As Integer)
    frmuser.Show
    'frmuser.Left = 0
    'frmuser.Top = 0
    If Mid(frmmainmenu.Caption, 49, 5) = "ADMIN" Then
        frmuser.Height = 7815
        frmuser.txtuser.Text = Mid(frmmainmenu.Caption, 41, 5)
        Else
            frmuser.txtuser.Text = Mid(frmmainmenu.Caption, 41, 5)
            frmuser.Height = 3945
            frmuser.txtpassword.Enabled = False
            frmuser.txtinitial.Enabled = False
            frmuser.txttype.Enabled = False
            frmuser.cmdnew.Visible = False
            frmuser.cmddelete.Visible = False
            frmuser.cmdedit.Height = 1815
            frmuser.cmdedit.Top = 1440
            frmuser.cmdedit.Caption = "Change Password"
            frmuser.txtuser.Enabled = False
    End If
End Sub
