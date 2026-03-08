VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmcustomer 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - CUSTOMER"
   ClientHeight    =   9255
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10695
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9255
   ScaleWidth      =   10695
   Begin MSAdodcLib.Adodc adonew 
      Height          =   330
      Left            =   9360
      Top             =   0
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
   Begin VB.TextBox txtnew 
      BackColor       =   &H00C0FFFF&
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
      Left            =   2760
      MaxLength       =   12
      TabIndex        =   26
      Top             =   0
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtkode 
      BackColor       =   &H00C0FFFF&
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
      Left            =   1320
      MaxLength       =   8
      TabIndex        =   25
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtsearchatt 
      BackColor       =   &H00C0FFFF&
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
      Left            =   7320
      MaxLength       =   50
      TabIndex        =   12
      Top             =   4800
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.TextBox txtsearchaddress 
      BackColor       =   &H00C0FFFF&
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
      Left            =   7320
      MaxLength       =   100
      TabIndex        =   11
      Top             =   4800
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.CommandButton cmddelete 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Delete Customer"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   7200
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3600
      Width           =   3240
   End
   Begin VB.CommandButton cmdedit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Edit Customer"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   3720
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3600
      Width           =   3240
   End
   Begin VB.TextBox txtatt 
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
      Left            =   2760
      MaxLength       =   50
      TabIndex        =   3
      Top             =   3000
      Width           =   7695
   End
   Begin VB.TextBox txtaddress 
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
      Height          =   645
      Left            =   2760
      MaxLength       =   50
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   2280
      Width           =   7695
   End
   Begin VB.TextBox txtname 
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
      Left            =   2760
      MaxLength       =   50
      TabIndex        =   1
      Top             =   1800
      Width           =   7695
   End
   Begin VB.CommandButton cmdnew 
      BackColor       =   &H00FFFFFF&
      Caption         =   "New Customer"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   240
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3600
      Width           =   3240
   End
   Begin VB.TextBox txtno 
      BackColor       =   &H00C0FFFF&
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
      Left            =   2760
      MaxLength       =   12
      TabIndex        =   0
      Top             =   1300
      Width           =   1935
   End
   Begin VB.OptionButton optcust 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Name"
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
      Left            =   2760
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   7
      Top             =   4800
      Width           =   975
   End
   Begin VB.OptionButton optcust 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Address"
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
      Left            =   3960
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   8
      Top             =   4800
      Width           =   1215
   End
   Begin VB.OptionButton optcust 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Attention To"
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
      Left            =   5400
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   9
      Top             =   4800
      Width           =   1695
   End
   Begin VB.TextBox txtsearchname 
      BackColor       =   &H00C0FFFF&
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
      Left            =   7320
      MaxLength       =   50
      TabIndex        =   10
      Top             =   4800
      Visible         =   0   'False
      Width           =   3135
   End
   Begin MSAdodcLib.Adodc adoproc 
      Height          =   330
      Left            =   0
      Top             =   0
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
   Begin MSAdodcLib.Adodc adocust 
      Height          =   330
      Left            =   0
      Top             =   360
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
      Left            =   0
      Top             =   720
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
   Begin MSDataGridLib.DataGrid dguser 
      Bindings        =   "frmcustomer.frx":0000
      Height          =   3615
      Left            =   240
      TabIndex        =   13
      Top             =   5400
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   6376
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   22
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   12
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
   Begin VB.Line Line2 
      BorderWidth     =   5
      X1              =   240
      X2              =   10440
      Y1              =   4560
      Y2              =   4560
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
      Left            =   2640
      TabIndex        =   24
      Top             =   3000
      Width           =   135
   End
   Begin VB.Label Label8 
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
      Left            =   2640
      TabIndex        =   23
      Top             =   1320
      Width           =   135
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
      Left            =   2640
      TabIndex        =   22
      Top             =   1800
      Width           =   135
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Attention To"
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
      TabIndex        =   21
      Top             =   3000
      Width           =   2295
   End
   Begin VB.Label Label5 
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
      Height          =   255
      Left            =   240
      TabIndex        =   20
      Top             =   2280
      Width           =   2295
   End
   Begin VB.Label Label4 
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
      Height          =   255
      Left            =   240
      TabIndex        =   19
      Top             =   1800
      Width           =   2295
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "C U S T O M E R"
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
      TabIndex        =   18
      Top             =   120
      Width           =   10215
   End
   Begin VB.Line Line1 
      BorderWidth     =   5
      X1              =   240
      X2              =   10440
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Customer No"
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
      TabIndex        =   17
      Top             =   1320
      Width           =   2295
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
      Left            =   2640
      TabIndex        =   16
      Top             =   2280
      Width           =   135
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
      Left            =   2640
      TabIndex        =   15
      Top             =   4845
      Width           =   135
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Search Customer By :"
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
      TabIndex        =   14
      Top             =   4845
      Width           =   2415
   End
End
Attribute VB_Name = "frmcustomer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmddelete_Click()
    If cmddelete.Caption = "Delete Customer" Then
        cmdnew.Caption = "New Customer"
        cmdnew.Enabled = False
        cmdedit.Caption = "Cancel"
        cmddelete.Caption = "Delete"
        txtno.Text = ""
        txtno.SetFocus
        ElseIf cmddelete.Caption = "Delete" Then
            adoproc.RecordSource = "call proc_delete_customer('" & txtno.Text & "')"
            adoproc.Refresh
            MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Delete Data Customer"
            
            cmdnew.Caption = "New Customer"
            cmdnew.Enabled = True
            cmdedit.Caption = "Edit Customer"
            cmddelete.Caption = "Delete Customer"
            cmddelete.Enabled = True
            txtno.Text = ""
            txtno.SetFocus
    End If
End Sub

Private Sub cmdedit_Click()
    If cmdedit.Caption = "Edit Customer" Then
        cmdnew.Caption = "Update"
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        cmddelete.Caption = "Delete Customer"
        txtno.Text = ""
        txtno.SetFocus
        txtname.Enabled = True
        txtaddress.Enabled = True
        txtatt.Enabled = True
        ElseIf cmdedit.Caption = "Cancel" Then
            cmdnew.Caption = "New Customer"
            cmdedit.Caption = "Edit Customer"
            cmddelete.Caption = "Delete Customer"
            cmddelete.Enabled = True
            cmdnew.Enabled = True
            txtname.Enabled = False
            txtaddress.Enabled = False
            txtatt.Enabled = False
            txtno.Enabled = True
            txtno.Text = ""
            txtno.SetFocus
    End If
End Sub

Private Sub cmdnew_Click()
    If cmdnew.Caption = "New Customer" Then
        cmdnew.Caption = "Save"
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        cmddelete.Caption = "Delete Customer"
        txtno.Text = ""
        txtname.Enabled = True
        txtname.SetFocus
        txtname.Text = ""
        txtaddress.Enabled = True
        txtaddress.Text = ""
        txtatt.Enabled = True
        txtatt.Text = ""
        adonew.RecordSource = "call proc_new_customer_no('" & txtkode.Text & "')"
        adonew.Refresh
        txtnew.Text = adonew.Recordset.Fields(0).Value
        txtno.Enabled = False
        ElseIf cmdnew.Caption = "Save" Then
            If txtname.Text = "" Then
                MsgBox "Customer Name cannot be empty!", vbOKOnly, "Insert New Customer"
                txtname.SetFocus
                Else
                    adoproc.RecordSource = "call proc_insert_customer('" & txtnew.Text & "', '" & txtname.Text & "', '" & txtaddress.Text & "', '" & txtatt.Text & "')"
                    adoproc.Refresh
                    MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert New Data Customer"
            
                    cmdnew.Caption = "New Customer"
                    cmdedit.Caption = "Edit Customer"
                    cmddelete.Caption = "Delete Customer"
                    cmddelete.Enabled = True
                    txtno.Enabled = True
                    txtno.Text = ""
                    txtno.SetFocus
                    txtname.Enabled = False
                    txtaddress.Enabled = False
                    txtatt.Enabled = False
            End If
            ElseIf cmdnew.Caption = "Update" Then
                If txtname.Text = "" Then
                    MsgBox "Customer Name cannot be empty!", vbOKOnly, "Insert New Customer"
                    txtname.SetFocus
                    Else
                        adoproc.RecordSource = "call proc_update_customer('" & txtno.Text & "', '" & txtname.Text & "', '" & txtaddress.Text & "', '" & txtatt.Text & "')"
                        adoproc.Refresh
                        MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Update Data Customer"
            
                        cmdnew.Caption = "New Customer"
                        cmdedit.Caption = "Edit Customer"
                        cmddelete.Caption = "Delete Customer"
                        cmddelete.Enabled = True
                        txtname.Enabled = False
                        txtaddress.Enabled = False
                        txtatt.Enabled = False
                        txtno.Text = ""
                        txtno.SetFocus
                End If
    End If
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
    
    txtkode = Format$(Date, "YYYYMMDD")
    
    adocust.ConnectionString = s
    adocust.CommandType = adCmdText
    
    adochange.ConnectionString = s
    adochange.CommandType = adCmdText
    
    adoproc.ConnectionString = s
    adoproc.CommandType = adCmdText
    
    adonew.ConnectionString = s
    adonew.CommandType = adCmdText
End Sub

Private Sub optcust_Click(Index As Integer)
    Select Case Index
        Case 0:
            txtsearchname.Visible = True
            txtsearchaddress.Visible = False
            txtsearchatt.Visible = False
            txtsearchname.Text = ""
            txtsearchname.SetFocus
        Case 1:
            txtsearchname.Visible = False
            txtsearchaddress.Visible = True
            txtsearchatt.Visible = False
            txtsearchaddress.Text = ""
            txtsearchaddress.SetFocus
        Case 2:
            txtsearchname.Visible = False
            txtsearchaddress.Visible = False
            txtsearchatt.Visible = True
            txtsearchatt.Text = ""
            txtsearchatt.SetFocus
    End Select
End Sub

Private Sub txtno_Change()
    adochange.RecordSource = "select * from customer where customer_no = '" & txtno.Text & "'"
    adochange.Refresh
    If Not adochange.Recordset.EOF Then
        txtname.Text = adochange.Recordset.Fields(1).Value
        txtaddress.Text = adochange.Recordset.Fields(2).Value
        txtatt.Text = adochange.Recordset.Fields(3).Value
        Else
            txtname.Text = ""
            txtaddress.Text = ""
            txtatt.Text = ""
    End If
End Sub

Private Sub txtsearchaddress_Change()
    adocust.RecordSource = "select customer_no as 'Customer No', customer_name as 'Customer Name', customer_address as 'Customer Address', attention_to as 'Attention To' from customer where customer_address like '%" & txtsearchaddress.Text & "%' group by(customer_no)"
    adocust.Refresh
End Sub

Private Sub txtsearchatt_Change()
    adocust.RecordSource = "select customer_no as 'Customer No', customer_name as 'Customer Name', customer_address as 'Customer Address', attention_to as 'Attention To' from customer where attention_to like '" & txtsearchatt.Text & "' group by(customer_no)"
    adocust.Refresh
End Sub

Private Sub txtsearchname_Change()
    adocust.RecordSource = "select customer_no as 'Customer No', customer_name as 'Customer Name', customer_address as 'Customer Address', attention_to as 'Attention To' from customer where customer_name like '%" & txtsearchname.Text & "%' group by(customer_no)"
    adocust.Refresh
End Sub
