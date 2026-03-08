VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmuser 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - USER"
   ClientHeight    =   7335
   ClientLeft      =   195
   ClientTop       =   525
   ClientWidth     =   7575
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7335
   ScaleWidth      =   7575
   Begin VB.ComboBox cmbtype 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      ItemData        =   "frmuser.frx":0000
      Left            =   6240
      List            =   "frmuser.frx":000D
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   2450
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSAdodcLib.Adodc adoproc 
      Height          =   330
      Left            =   120
      Top             =   2040
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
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
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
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
   Begin MSAdodcLib.Adodc adochange 
      Height          =   330
      Left            =   120
      Top             =   2400
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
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
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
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
   Begin VB.TextBox txtsearchtype 
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6360
      MaxLength       =   5
      TabIndex        =   13
      Top             =   3600
      Width           =   855
   End
   Begin VB.TextBox txtsearchinitial 
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6360
      MaxLength       =   2
      TabIndex        =   14
      Top             =   3600
      Width           =   855
   End
   Begin MSAdodcLib.Adodc adouser 
      Height          =   330
      Left            =   120
      Top             =   2760
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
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
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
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
   Begin VB.TextBox txtsearchuser 
      BackColor       =   &H00C0FFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6360
      MaxLength       =   5
      TabIndex        =   12
      Top             =   3600
      Width           =   855
   End
   Begin VB.OptionButton optuser 
      BackColor       =   &H00FFFFFF&
      Caption         =   "User Type"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   2
      Left            =   4800
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   11
      Top             =   3600
      Width           =   1455
   End
   Begin VB.OptionButton optuser 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Initial"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   3720
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   10
      Top             =   3600
      Width           =   975
   End
   Begin VB.OptionButton optuser 
      BackColor       =   &H00FFFFFF&
      Caption         =   "User Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   0
      Left            =   2160
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   9
      Top             =   3600
      Width           =   1575
   End
   Begin MSDataGridLib.DataGrid dguser 
      Bindings        =   "frmuser.frx":0026
      Height          =   3015
      Left            =   240
      TabIndex        =   0
      Top             =   4080
      Width           =   7095
      _ExtentX        =   12515
      _ExtentY        =   5318
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   20
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   9.75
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
            LCID            =   1033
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
            LCID            =   1033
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
   Begin VB.TextBox txttype 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6240
      MaxLength       =   5
      TabIndex        =   6
      Top             =   2400
      Width           =   855
   End
   Begin VB.TextBox txtinitial 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6240
      MaxLength       =   2
      TabIndex        =   8
      Top             =   2880
      Width           =   495
   End
   Begin VB.TextBox txtpassword 
      BackColor       =   &H00FFFFFF&
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6240
      MaxLength       =   6
      TabIndex        =   5
      Top             =   1920
      Width           =   1095
   End
   Begin VB.TextBox txtuser 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   6240
      MaxLength       =   5
      TabIndex        =   4
      Top             =   1440
      Width           =   855
   End
   Begin VB.CommandButton cmddelete 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Delete User"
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
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2760
      Width           =   4095
   End
   Begin VB.CommandButton cmdedit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Edit User"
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
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2040
      Width           =   4095
   End
   Begin VB.CommandButton cmdnew 
      BackColor       =   &H00FFFFFF&
      Caption         =   "New User"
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
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1440
      Width           =   4095
   End
   Begin VB.Line Line2 
      BorderWidth     =   5
      X1              =   240
      X2              =   7320
      Y1              =   3480
      Y2              =   3480
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Search User by"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   25
      Top             =   3645
      Width           =   1815
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2040
      TabIndex        =   24
      Top             =   3645
      Width           =   135
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6120
      TabIndex        =   23
      Top             =   2880
      Width           =   135
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "User Type"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4560
      TabIndex        =   22
      Top             =   2400
      Width           =   1455
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6120
      TabIndex        =   21
      Top             =   2400
      Width           =   135
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Initial"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4560
      TabIndex        =   20
      Top             =   2880
      Width           =   1455
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6120
      TabIndex        =   19
      Top             =   1920
      Width           =   135
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Password"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4560
      TabIndex        =   18
      Top             =   1920
      Width           =   1455
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   ":"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6120
      TabIndex        =   17
      Top             =   1440
      Width           =   135
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "User Name"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   4560
      TabIndex        =   16
      Top             =   1440
      Width           =   1455
   End
   Begin VB.Line Line1 
      BorderWidth     =   5
      X1              =   240
      X2              =   7320
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "USER"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   36
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   240
      TabIndex        =   15
      Top             =   120
      Width           =   7215
   End
End
Attribute VB_Name = "frmuser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmbtype_GotFocus()
    cmbtype.BackColor = &HC0FFFF
End Sub

Private Sub cmbtype_LostFocus()
    cmbtype.BackColor = &HFFFFFF
End Sub

Private Sub cmddelete_Click()
    If cmddelete.Caption = "Delete User" Then
        cmdnew.Enabled = False
        cmdedit.Enabled = True
        cmdedit.Caption = "Cancel"
        cmddelete.Caption = "Delete"
        txtuser.Enabled = True
        txtuser.Text = ""
        txtuser.SetFocus
        ElseIf cmddelete.Caption = "Delete" Then
            adoproc.RecordSource = "call proc_delete_user('" & txtuser.Text & "')"
            adoproc.Refresh
            MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Delete User Data"
            cmdnew.Enabled = True
            cmdnew.Caption = "New User"
            cmdedit.Enabled = True
            cmdedit.Caption = "Edit User"
            cmddelete.Caption = "Delete User"
            txtuser.Text = ""
            txtuser.Enabled = False
    End If
    End Sub

Private Sub cmdedit_Click()
    If cmdedit.Caption = "Cancel" Then
        txtuser.Text = ""
        txtpassword.Text = ""
        txtinitial.Text = ""
        txttype.Text = ""
        txtuser.Enabled = False
        txtpassword.Enabled = False
        txttype.Visible = True
        txttype.Enabled = False
        cmbtype.Visible = False
        txtinitial.Enabled = False
        cmdedit.Caption = "Edit User"
        cmdnew.Caption = "New User"
        cmdnew.Enabled = True
        cmddelete.Caption = "Delete User"
        cmddelete.Enabled = True
        ElseIf cmdedit.Caption = "Edit User" Then
            cmdnew.Enabled = True
            cmdnew.Caption = "Update"
            cmddelete.Enabled = False
            cmdedit.Caption = "Cancel"
            txtuser.Text = ""
            txtpassword.Text = ""
            txttype.Text = ""
            txttype.Visible = False
            cmbtype.Visible = True
            txtinitial.Text = ""
            txtuser.Enabled = True
            txtpassword.Enabled = True
            txtinitial.Enabled = True
            txttype.Enabled = True
            txtuser.SetFocus
            ElseIf cmdedit.Caption = "Change Password" Then
                cmdedit.Caption = "Done"
                txtpassword.Enabled = True
                txttype.Visible = True
                txtpassword.SetFocus
                ElseIf cmdedit.Caption = "Done" Then
                    If Not txtpassword.Text = "" Then
                        adoproc.RecordSource = "call proc_update_user('" & txtuser.Text & "', '" & txtpassword.Text & "', '" & txttype.Text & "', '" & txtinitial.Text & "')"
                        adoproc.Refresh
                        MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Update User Data"
                        frmuser.txtuser.Text = Mid(frmmainmenu.Caption, 41, 5)
                    frmuser.txtpassword.Enabled = False
                    frmuser.cmdedit.Caption = "Change Password"
                        Else
                            MsgBox "Password cannot be empty! Should be 6 Character.", vbOKOnly, "Error"
                            txtpassword.SetFocus
                    
                    
                    End If
            End If
    
End Sub

Private Sub cmdnew_Click()
    If cmdnew.Caption = "New User" Then
        cmdnew.Caption = "Save"
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        txtuser.Enabled = True
        txtpassword.Enabled = True
        txttype.Visible = False
        txttype.Enabled = True
        cmbtype.Visible = True
        txtinitial.Enabled = True
        txtuser.Text = ""
        txtpassword.Text = ""
        txtinitial.Text = ""
        txttype.Text = ""
        txtuser.SetFocus
        ElseIf cmdnew.Caption = "Save" Then
            If txtuser.Text = "" Then
                MsgBox "User Name cannot be empty! Should be 5 Character.", vbOKOnly, "Error"
                txtuser.SetFocus
                ElseIf txtpassword.Text = "" Then
                MsgBox "Password cannot be empty! Should be 6 Character.", vbOKOnly, "Error"
                txtpassword.SetFocus
                ElseIf cmbtype.Text = "" Then
                MsgBox "User Type cannot be empty! Please choose one.", vbOKOnly, "Error"
                cmbtype.SetFocus
                ElseIf txtinitial.Text = "" Then
                MsgBox "Initial cannot be empty! Should be 2 Character.", vbOKOnly, "Error"
                txtinitial.SetFocus
            Else
            adoproc.RecordSource = "call proc_insert_user('" & txtuser.Text & "', '" & txtpassword.Text & "', '" & cmbtype.Text & "', '" & txtinitial.Text & "')"
            adoproc.Refresh
            MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert New User Data"
            txtuser.SetFocus
            cmdnew.Caption = "New User"
            cmdedit.Caption = "Edit User"
            cmddelete.Enabled = True
            txtuser.Text = ""
            txtpassword.Text = ""
            txtinitial.Text = ""
            txttype.Text = ""
            txtuser.Enabled = False
            txtpassword.Enabled = False
            txttype.Enabled = False
            txttype.Visible = True
            cmbtype.Visible = False
            txtinitial.Enabled = False
            End If
            ElseIf cmdnew.Caption = "Update" Then
                If txtuser.Text = "" Then
                MsgBox "User Name cannot be empty!", vbOKOnly, "Error"
                txtuser.SetFocus
                ElseIf txtpassword.Text = "" Then
                    MsgBox "Password cannot be empty!", vbOKOnly, "Error"
                    txtpassword.SetFocus
                    ElseIf cmbtype.Text = "" Then
                        MsgBox "User Type cannot be empty!", vbOKOnly, "Error"
                        cmbtype.SetFocus
                        ElseIf txtinitial.Text = "" Then
                            MsgBox "Initial cannot be empty!", vbOKOnly, "Error"
                            txtinitial.SetFocus
                            Else
                                adoproc.RecordSource = "call proc_update_user('" & txtuser.Text & "', '" & txtpassword.Text & "', '" & cmbtype.Text & "', '" & txtinitial.Text & "')"
                                adoproc.Refresh
                                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Update User Data"
                                txtuser.Text = ""
                                txtpassword.Text = ""
                                txttype.Text = ""
                                txtinitial.Text = ""
                                txtuser.Enabled = False
                                txtpassword.Enabled = False
                                txttype.Enabled = False
                                txttype.Visible = True
                                cmbtype.Visible = False
                                txtinitial.Enabled = False
                                cmdnew.Enabled = True
                                cmdedit.Caption = "Edit User"
                                cmdnew.Caption = "New User"
                                cmddelete.Enabled = True
    End If
    End If
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
    
    adouser.ConnectionString = s
    adouser.CommandType = adCmdText
    
    adochange.ConnectionString = s
    adochange.CommandType = adCmdText
    
    adoproc.ConnectionString = s
    adoproc.CommandType = adCmdText
End Sub


Private Sub optuser_Click(Index As Integer)
Select Case Index
Case 0:
        txtsearchuser.Visible = True
        txtsearchuser.Enabled = True
        txtsearchinitial.Visible = False
        txtsearchinitial.Enabled = False
        txtsearchtype.Visible = False
        txtsearchtype.Enabled = False
        txtsearchuser.Text = ""
        txtsearchuser.SetFocus
Case 1:
        txtsearchuser.Visible = False
        txtsearchuser.Enabled = False
        txtsearchinitial.Visible = True
        txtsearchinitial.Enabled = True
        txtsearchtype.Visible = False
        txtsearchtype.Enabled = False
        txtsearchinitial.Text = ""
        txtsearchinitial.SetFocus
Case 2:
        txtsearchuser.Visible = False
        txtsearchuser.Enabled = False
        txtsearchinitial.Visible = False
        txtsearchinitial.Enabled = False
        txtsearchtype.Visible = True
        txtsearchtype.Enabled = True
        txtsearchtype.Text = ""
        txtsearchtype.SetFocus
End Select
End Sub

Private Sub txtinitial_GotFocus()
    txtinitial.BackColor = &HC0FFFF
End Sub

Private Sub txtinitial_LostFocus()
    txtinitial.BackColor = &HFFFFFF
End Sub

Private Sub txtpassword_GotFocus()
    txtpassword.BackColor = &HC0FFFF
End Sub

Private Sub txtpassword_LostFocus()
    txtpassword.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchinitial_Change()
    adouser.RecordSource = "select user_name as 'USER NAME', password as 'PASSWORD', initial as 'INITIAL', user_type as 'USER TYPE' from user where initial like '" & txtsearchinitial.Text & "' group by user_name"
    adouser.Refresh
End Sub

Private Sub txtsearchtype_Change()
    adouser.RecordSource = "select user_name as 'USER NAME', password as 'PASSWORD', initial as 'INITIAL', user_type as 'USER TYPE' from user where user_type like '" & txtsearchtype.Text & "' group by user_name"
    adouser.Refresh
End Sub

Private Sub txtsearchuser_Change()
    adouser.RecordSource = "select user_name as 'USER NAME', password as 'PASSWORD', initial as 'INITIAL', user_type as 'USER TYPE' from user where user_name like '" & txtsearchuser.Text & "' group by user_name"
    adouser.Refresh
End Sub

Private Sub txttype_GotFocus()
    txttype.BackColor = &HC0FFFF
End Sub

Private Sub txttype_LostFocus()
    txttype.BackColor = &HFFFFFF
End Sub

Private Sub txtuser_Change()
    adochange.RecordSource = "select * from user where user_name = '" & txtuser.Text & "'"
    adochange.Refresh
    If Not adochange.Recordset.EOF Then
            txtpassword.Text = adochange.Recordset.Fields(1).Value
            txttype.Text = adochange.Recordset.Fields(2).Value
            cmbtype.Text = adochange.Recordset.Fields(2).Value
            txtinitial.Text = adochange.Recordset.Fields(3).Value
            Else
                txtpassword.Text = ""
                txtinitial.Text = ""
                txttype.Text = ""
    End If
End Sub

Private Sub txtuser_GotFocus()
    txtuser.BackColor = &HC0FFFF
End Sub

Private Sub txtuser_LostFocus()
    txtuser.BackColor = &HFFFFFF
End Sub
