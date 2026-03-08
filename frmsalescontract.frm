VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmsalescontract 
   BackColor       =   &H00FFFFFF&
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - SALES CONTRACT"
   ClientHeight    =   14685
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   19080
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   14685
   ScaleWidth      =   19080
   WindowState     =   2  'Maximized
   Begin MSAdodcLib.Adodc adocontract 
      Height          =   330
      Left            =   240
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
   Begin VB.OptionButton optcontract 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Contract Type"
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
      Left            =   8640
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   2
      Top             =   1320
      Width           =   1815
   End
   Begin VB.OptionButton optcontract 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Customer Name"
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
      Left            =   6120
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   1
      Top             =   1320
      Width           =   2055
   End
   Begin VB.OptionButton optcontract 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Contract No"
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
      Left            =   3960
      MaskColor       =   &H00FFFFFF&
      TabIndex        =   0
      Top             =   1320
      Width           =   1695
   End
   Begin VB.ComboBox cmbtype 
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
      Height          =   390
      ItemData        =   "frmsalescontract.frx":0000
      Left            =   3960
      List            =   "frmsalescontract.frx":0010
      Style           =   2  'Dropdown List
      TabIndex        =   5
      Top             =   1800
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.TextBox txtname 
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
      Left            =   3960
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   6
      Top             =   1800
      Visible         =   0   'False
      Width           =   10215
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
      Left            =   3960
      MaxLength       =   12
      TabIndex        =   4
      Top             =   1800
      Visible         =   0   'False
      Width           =   1935
   End
   Begin MSDataGridLib.DataGrid dguser 
      Bindings        =   "frmsalescontract.frx":0038
      Height          =   12015
      Left            =   240
      TabIndex        =   7
      Top             =   2400
      Width           =   18615
      _ExtentX        =   32835
      _ExtentY        =   21193
      _Version        =   393216
      HeadLines       =   1
      RowHeight       =   21
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   11.25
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
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Search Sales Contract By"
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
      TabIndex        =   9
      Top             =   1320
      Width           =   3495
   End
   Begin VB.Line Line1 
      BorderWidth     =   5
      X1              =   240
      X2              =   18840
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "S A L E S   C O N T R A C T"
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
      TabIndex        =   8
      Top             =   120
      Width           =   18615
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
      Left            =   3840
      TabIndex        =   3
      Top             =   1320
      Width           =   135
   End
End
Attribute VB_Name = "frmsalescontract"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmbtype_Click()
    adocontract.RecordSource = "Select no_po as 'Contract No', customer_name as 'Customer Name', contract_type as 'Contract Type', date_sent as 'Date Sent', remark as 'Remark' from customer_contract where contract_type = '" & cmbtype.Text & "'"
    adocontract.Refresh
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
    
    adocontract.ConnectionString = s
    adocontract.CommandType = adCmdText
End Sub

Private Sub optcontract_Click(Index As Integer)
    Select Case Index
        Case 0:
            txtno.Visible = True
            txtno.Enabled = True
            txtno.SetFocus
            txtname.Visible = False
            txtname.Enabled = False
            cmbtype.Visible = False
            cmbtype.Enabled = False
        Case 1:
            txtno.Visible = False
            txtno.Enabled = False
            txtname.Visible = True
            txtname.Enabled = True
            txtname.SetFocus
            cmbtype.Visible = False
            cmbtype.Enabled = False
        Case 2:
            txtno.Visible = False
            txtno.Enabled = False
            txtname.Visible = False
            txtname.Enabled = False
            cmbtype.Visible = True
            cmbtype.Enabled = True
            cmbtype.SetFocus
    End Select
End Sub

Private Sub txtname_Change()
    adocontract.RecordSource = "Select no_po as 'Contract No', customer_name as 'Customer Name', contract_type as 'Contract Type', date_sent as 'Date Sent', remark as 'Remark' from customer_contract where customer_name like '" & txtname.Text & "'"
    adocontract.Refresh
End Sub

Private Sub txtno_Change()
    adocontract.RecordSource = "Select no_po as 'Contract No', customer_name as 'Customer Name', contract_type as 'Contract Type', date_sent as 'Date Sent', remark as 'Remark' from customer_contract where no_po like '" & txtno.Text & "'"
    adocontract.Refresh
End Sub
