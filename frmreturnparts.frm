VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmreturnparts 
   BackColor       =   &H00FFFFFF&
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - RETURN PARTS"
   ClientHeight    =   14655
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   19080
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   14655
   ScaleWidth      =   19080
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtupdate 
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
      Left            =   0
      MaxLength       =   12
      TabIndex        =   42
      Top             =   960
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtnomor 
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
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   1320
      MaxLength       =   12
      TabIndex        =   26
      Top             =   0
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.TextBox txtkode 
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
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   0
      MaxLength       =   8
      TabIndex        =   25
      Top             =   600
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.TextBox txtdate 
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
      ForeColor       =   &H00000000&
      Height          =   390
      Left            =   1320
      MaxLength       =   10
      TabIndex        =   24
      Top             =   600
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.TextBox txtuser 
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
      Left            =   0
      MaxLength       =   2
      TabIndex        =   23
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSAdodcLib.Adodc adono 
      Height          =   330
      Left            =   1320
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
   Begin MSAdodcLib.Adodc adouser 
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
   Begin TabDlg.SSTab SSTab1 
      Height          =   12975
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   18615
      _ExtentX        =   32835
      _ExtentY        =   22886
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   617
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Return Parts"
      TabPicture(0)   =   "frmreturnparts.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label8"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label3"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label4"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label5"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label6"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label7"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label9"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label10"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label12"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label13"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label14"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label15"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label16"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "dgdeletereturnparts"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "dgtempreturnparts"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "adoproc"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "dgreturnparts"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "cmddelete"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "cmdedit"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "cmdnew"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "txtnoreturnparts"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtreturnparts"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "txtpo"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "txtremark"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtini"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtcust"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtdatereturnparts"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "adoreturnparts"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "adotemp"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "cmddeletepart"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).ControlCount=   31
      TabCaption(1)   =   "Search Return Parts"
      TabPicture(1)   =   "frmreturnparts.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtsearchreturnparts"
      Tab(1).Control(1)=   "txtsearchparts"
      Tab(1).Control(2)=   "txtsearchremark"
      Tab(1).Control(3)=   "txtsearchpo"
      Tab(1).Control(4)=   "txtsearchcustomer"
      Tab(1).Control(5)=   "txtsearchnomor"
      Tab(1).Control(6)=   "adosearch"
      Tab(1).Control(7)=   "dgsearch"
      Tab(1).Control(8)=   "dtfrom"
      Tab(1).Control(9)=   "dtto"
      Tab(1).Control(10)=   "Label11"
      Tab(1).Control(11)=   "Label24"
      Tab(1).Control(12)=   "Label23"
      Tab(1).Control(13)=   "Label22"
      Tab(1).Control(14)=   "Label21"
      Tab(1).Control(15)=   "Label20"
      Tab(1).Control(16)=   "Label19"
      Tab(1).Control(17)=   "Label25"
      Tab(1).Control(18)=   "Label26"
      Tab(1).Control(19)=   "Label27"
      Tab(1).ControlCount=   20
      Begin VB.TextBox txtsearchreturnparts 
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
         Left            =   -70560
         MaxLength       =   12
         TabIndex        =   52
         Top             =   1080
         Width           =   1935
      End
      Begin VB.TextBox txtsearchparts 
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
         Left            =   -70560
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   18
         Top             =   2520
         Width           =   13935
      End
      Begin VB.TextBox txtsearchremark 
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
         Left            =   -70560
         MaxLength       =   50
         TabIndex        =   19
         Top             =   3000
         Width           =   13935
      End
      Begin VB.TextBox txtsearchpo 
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
         Left            =   -70560
         MaxLength       =   12
         TabIndex        =   16
         Top             =   1560
         Width           =   1935
      End
      Begin VB.TextBox txtsearchcustomer 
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
         Left            =   -70560
         MaxLength       =   50
         TabIndex        =   17
         Top             =   2040
         Width           =   13935
      End
      Begin VB.TextBox txtsearchnomor 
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
         Left            =   -70560
         MaxLength       =   12
         TabIndex        =   15
         Top             =   600
         Width           =   1935
      End
      Begin VB.CommandButton cmddeletepart 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Delete Return Parts (Some Parts)"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   14280
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   11880
         Width           =   4080
      End
      Begin MSAdodcLib.Adodc adotemp 
         Height          =   330
         Left            =   240
         Top             =   6600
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
      Begin MSAdodcLib.Adodc adoreturnparts 
         Height          =   330
         Left            =   240
         Top             =   7080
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
      Begin VB.TextBox txtdatereturnparts 
         BackColor       =   &H00FFFFFF&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "dd-MM-yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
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
         Left            =   16680
         MaxLength       =   12
         TabIndex        =   2
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox txtcust 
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
         Left            =   2760
         MaxLength       =   100
         TabIndex        =   4
         Top             =   1680
         Width           =   15615
      End
      Begin VB.TextBox txtini 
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
         Left            =   17880
         MaxLength       =   2
         TabIndex        =   7
         Top             =   2640
         Width           =   495
      End
      Begin VB.TextBox txtremark 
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
         Left            =   2760
         MaxLength       =   50
         TabIndex        =   6
         Top             =   2640
         Width           =   7695
      End
      Begin VB.TextBox txtpo 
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
         Left            =   2760
         MaxLength       =   12
         TabIndex        =   5
         Top             =   2160
         Width           =   1935
      End
      Begin VB.TextBox txtreturnparts 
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
         Left            =   2760
         MaxLength       =   12
         TabIndex        =   3
         Top             =   1200
         Width           =   1935
      End
      Begin VB.TextBox txtnoreturnparts 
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
         Left            =   2760
         MaxLength       =   12
         TabIndex        =   1
         Top             =   720
         Width           =   1935
      End
      Begin VB.CommandButton cmdnew 
         BackColor       =   &H00FFFFFF&
         Caption         =   "New Return Parts"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   11880
         Width           =   4200
      End
      Begin VB.CommandButton cmdedit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Update Return Parts"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   4920
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   11880
         Width           =   4200
      End
      Begin VB.CommandButton cmddelete 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Delete Return Parts"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   9600
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   11880
         Width           =   4200
      End
      Begin MSAdodcLib.Adodc adosearch 
         Height          =   330
         Left            =   -74760
         Top             =   1320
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
      Begin MSDataGridLib.DataGrid dgsearch 
         Bindings        =   "frmreturnparts.frx":0038
         Height          =   9135
         Left            =   -74760
         TabIndex        =   22
         Top             =   3600
         Width           =   18135
         _ExtentX        =   31988
         _ExtentY        =   16113
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   22
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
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
      Begin MSDataGridLib.DataGrid dgreturnparts 
         Bindings        =   "frmreturnparts.frx":0050
         Height          =   8415
         Left            =   240
         TabIndex        =   9
         Top             =   3240
         Width           =   18135
         _ExtentX        =   31988
         _ExtentY        =   14843
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   22
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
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
      Begin MSAdodcLib.Adodc adoproc 
         Height          =   330
         Left            =   240
         Top             =   7440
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
      Begin MSDataGridLib.DataGrid dgtempreturnparts 
         Bindings        =   "frmreturnparts.frx":006D
         Height          =   8415
         Left            =   240
         TabIndex        =   8
         Top             =   3240
         Visible         =   0   'False
         Width           =   18135
         _ExtentX        =   31988
         _ExtentY        =   14843
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   22
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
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
      Begin MSDataGridLib.DataGrid dgdeletereturnparts 
         Bindings        =   "frmreturnparts.frx":0083
         Height          =   8415
         Left            =   240
         TabIndex        =   10
         Top             =   3240
         Visible         =   0   'False
         Width           =   18135
         _ExtentX        =   31988
         _ExtentY        =   14843
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   20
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
      Begin MSComCtl2.DTPicker dtfrom 
         Height          =   405
         Left            =   -67560
         TabIndex        =   20
         Top             =   1080
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   714
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   16777215
         Format          =   16580609
         CurrentDate     =   41121
         MinDate         =   32874
      End
      Begin MSComCtl2.DTPicker dtto 
         Height          =   405
         Left            =   -64560
         TabIndex        =   21
         Top             =   1080
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   714
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   16580609
         CurrentDate     =   41198
         MinDate         =   32874
      End
      Begin VB.Label Label11 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Return Parts :"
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
         Left            =   -72720
         TabIndex        =   53
         Top             =   1125
         Width           =   2055
      End
      Begin VB.Label Label24 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "To"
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
         Left            =   -65280
         TabIndex        =   51
         Top             =   1140
         Width           =   495
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Time Period"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -68280
         TabIndex        =   50
         Top             =   645
         Width           =   1935
      End
      Begin VB.Label Label22 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "From"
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
         Left            =   -68400
         TabIndex        =   49
         Top             =   1140
         Width           =   735
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Return Parts Remark :"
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
         Left            =   -73200
         TabIndex        =   48
         Top             =   3060
         Width           =   2535
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Parts Name :"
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
         Left            =   -72600
         TabIndex        =   47
         Top             =   2580
         Width           =   1935
      End
      Begin VB.Label Label19 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Customer :"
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
         Left            =   -72600
         TabIndex        =   46
         Top             =   2085
         Width           =   1935
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "No. Sales Contract :"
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
         Left            =   -73080
         TabIndex        =   45
         Top             =   1605
         Width           =   2415
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "No. Return Parts :"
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
         Left            =   -72720
         TabIndex        =   44
         Top             =   645
         Width           =   2055
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Search Return"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74760
         TabIndex        =   43
         Top             =   645
         Width           =   2415
      End
      Begin VB.Label Label16 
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
         Left            =   16560
         TabIndex        =   41
         Top             =   765
         Width           =   135
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Date Return Parts"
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
         Left            =   14160
         TabIndex        =   40
         Top             =   765
         Width           =   2295
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Input By"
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
         Left            =   16680
         TabIndex        =   38
         Top             =   2685
         Width           =   975
      End
      Begin VB.Label Label13 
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
         Left            =   17760
         TabIndex        =   37
         Top             =   2685
         Width           =   135
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Remark"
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
         TabIndex        =   36
         Top             =   2685
         Width           =   2295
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
         TabIndex        =   35
         Top             =   2685
         Width           =   135
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "No Contract"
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
         TabIndex        =   34
         Top             =   2205
         Width           =   2295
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
         TabIndex        =   33
         Top             =   2205
         Width           =   135
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Customer"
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
         TabIndex        =   32
         Top             =   1725
         Width           =   2295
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
         Left            =   2640
         TabIndex        =   31
         Top             =   1725
         Width           =   135
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Return Parts"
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
         TabIndex        =   30
         Top             =   1245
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
         TabIndex        =   29
         Top             =   1245
         Width           =   135
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "No Return Parts"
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
         TabIndex        =   28
         Top             =   765
         Width           =   2295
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
         TabIndex        =   27
         Top             =   765
         Width           =   135
      End
   End
   Begin MSAdodcLib.Adodc adotempdelete 
      Height          =   330
      Left            =   480
      Top             =   7560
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
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "R E T U R N   P A R T S"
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
      Left            =   600
      TabIndex        =   39
      Top             =   0
      Width           =   18255
   End
   Begin VB.Line Line1 
      BorderWidth     =   5
      X1              =   240
      X2              =   18840
      Y1              =   840
      Y2              =   840
   End
End
Attribute VB_Name = "frmreturnparts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim bo, rt As Integer
Dim available, qty As Integer


Private Sub cmddelete_Click()
    If cmddelete.Caption = "Delete Return Parts" Then
        cmdnew.Enabled = False
        txtnoreturnparts.Text = ""
        txtnoreturnparts.SetFocus
        cmdedit.Enabled = True
        cmdedit.Caption = "Cancel"
        cmddelete.Caption = "Delete"
        cmddeletepart.Enabled = False
        dgtempreturnparts.Visible = False
        dgreturnparts.Visible = True
        dgdeletereturnparts.Visible = False
        ElseIf cmddelete.Caption = "Delete" Then
            cmdnew.Enabled = True
            cmdedit.Caption = "Update Return Parts"
            cmddelete.Caption = "Delete Return Parts"
            cmddeletepart.Enabled = True
            dgtempreturnparts.Visible = False
            dgreturnparts.Visible = True
            dgdeletereturnparts.Visible = False
            adoproc.RecordSource = "select * from return_parts where no_return_parts = '" & txtnoreturnparts.Text & "'"
            adoproc.Refresh
            If Not adoproc.Recordset.EOF Then
                adoproc.RecordSource = "call proc_delete_return_parts('" & txtnoreturnparts.Text & "')"
                adoproc.Refresh
                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Message"
                Else
                    MsgBox "Return Parts Data Does Not Exist!", vbOKOnly, "Error"
            End If
            txtnoreturnparts.Text = ""
            txtnoreturnparts.SetFocus
    End If
End Sub

Private Sub cmddeletepart_Click()
        cmddeletepart.Enabled = False
        cmddelete.Enabled = False
        cmdedit.Caption = "Cancel"
        cmdnew.Enabled = False
        txtnoreturnparts.Enabled = True
        txtnoreturnparts.Text = ""
        txtnoreturnparts.SetFocus
        txtreturnparts.Enabled = False
        txtcust.Enabled = False
        txtpo.Enabled = False
        txtremark.Enabled = False
        dgtempreturnparts.Visible = False
        dgreturnparts.Visible = False
        dgdeletereturnparts.Visible = True
        adotempdelete.Refresh
        adotempdelete.Recordset.AddNew
End Sub

Private Sub cmdedit_Click()
    If cmdedit.Caption = "Cancel" Then
        cmdnew.Caption = "New Return Parts"
        cmdnew.Enabled = True
        cmdedit.Caption = "Update Return Parts"
        cmddelete.Enabled = True
        cmddelete.Caption = "Delete Return Parts"
        cmddeletepart.Enabled = True
        txtnoreturnparts.Enabled = True
        txtnoreturnparts.Text = ""
        txtnoreturnparts.SetFocus
        txtreturnparts.Enabled = False
        txtcust.Enabled = False
        txtpo.Enabled = False
        txtremark.Enabled = False
        dgtempreturnparts.Visible = False
        dgreturnparts.Visible = True
        dgdeletereturnparts.Visible = False
        adoproc.RecordSource = "call proc_delete_temp_return_parts()"
        adoproc.Refresh
        adoproc.RecordSource = "call proc_delete_temp_delete_return_parts()"
        adoproc.Refresh
        adotemp.Refresh
        adotempdelete.Refresh
        adoreturnparts.RecordSource = "select qty_return_parts as 'Qty_Return_Parts', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_return_parts inner join parts using(part_no) where no_return_parts = ''"
        adoreturnparts.Refresh
        ElseIf cmdedit.Caption = "Update Return Parts" Then
            cmdnew.Caption = "Update"
            cmdnew.Enabled = True
            cmdedit.Caption = "Cancel"
            cmdedit.Enabled = True
            cmddelete.Enabled = False
            cmddeletepart.Enabled = False
            txtnoreturnparts.Text = ""
            txtnoreturnparts.SetFocus
            txtreturnparts.Enabled = True
            txtcust.Enabled = True
            txtpo.Enabled = True
            txtremark.Enabled = True
            dgtempreturnparts.Visible = True
            dgreturnparts.Visible = False
            dgdeletereturnparts.Visible = False
            adoproc.RecordSource = "call proc_delete_temp_return_parts()"
            adoproc.Refresh
            adotemp.Refresh
            adotemp.RecordSource = "select * from temp_return_parts"
            adotemp.Refresh
            adotemp.Recordset.AddNew
    End If
End Sub

Private Sub cmdnew_Click()
    If cmdnew.Caption = "New Return Parts" Then
        cmdnew.Caption = "Save"
        txtnoreturnparts.Text = ""
        txtnoreturnparts.SetFocus
        txtreturnparts.Enabled = True
        txtcust.Enabled = True
        txtpo.Enabled = True
        txtremark.Enabled = True
        cmdedit.Enabled = True
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        cmddeletepart.Enabled = False
        dgtempreturnparts.Visible = True
        dgreturnparts.Visible = False
        dgdeletereturnparts.Visible = False
        adono.RecordSource = "call proc_new_no_return_parts('" & txtkode.Text & "')"
        adono.Refresh
        txtnomor.Text = adono.Recordset.Fields(0).Value
        txtnoreturnparts.Text = adono.Recordset.Fields(0).Value
        txtnoreturnparts.Enabled = False
        txtdatereturnparts.Text = Format$(Date, "DD-MM-YYYY")
        txtini.Text = txtuser.Text
        adoproc.RecordSource = "call proc_delete_temp_return_parts()"
        adoproc.Refresh
        adotemp.Refresh
        adotemp.RecordSource = "select * from temp_return_parts"
        adotemp.Refresh
        adotemp.Recordset.AddNew
        ElseIf cmdnew.Caption = "Save" Then
            If txtcust.Text = "" Then
                MsgBox "Customer Cannot be Empty!", vbOKOnly, "Error"
                txtcust.SetFocus
                Else
                    If Not dgtempreturnparts.Col = 0 Then
                        adotemp.Recordset.AddNew
                        dgtempreturnparts.Col = 0
                        adotemp.Refresh
                    End If
                        adoproc.RecordSource = "Call proc_insert_return_parts('" & txtnoreturnparts.Text & "', '" & txtreturnparts.Text & "', '" & txtcust.Text & "', '" & txtpo.Text & "', '" & txtremark.Text & "', '" & txtuser.Text & "')"
                        adoproc.Refresh
                        txtupdate.Text = txtnoreturnparts.Text
                        a = MsgBox("Do You Want To Print Return Parts Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                            If a = vbYes Then
                                'print
                                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert Return Parts Data"
                                ElseIf a = vbNo Then
                                    MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert Return Parts Data"
                            End If
                        cmdnew.Caption = "New Return Parts"
                        cmdedit.Enabled = True
                        cmdedit.Caption = "Update Return Parts"
                        cmddelete.Enabled = True
                        cmddeletepart.Enabled = True
                        txtnoreturnparts.Enabled = True
                        txtnoreturnparts.Text = txtupdate.Text
                        txtreturnparts.Enabled = False
                        txtcust.Enabled = False
                        txtpo.Enabled = False
                        txtremark.Enabled = False
                        dgtempreturnparts.Visible = False
                        dgreturnparts.Visible = True
                    dgdeletereturnparts.Visible = False
                    adoreturnparts.RecordSource = "select qty_return_parts as 'Qty_Return_Parts', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_return_parts inner join parts using(part_no) where no_return_parts = '" & txtupdate.Text & "'"
                    adoreturnparts.Refresh
            End If
            ElseIf cmdnew.Caption = "Update" Then
                If txtnoreturnparts.Text = "" Then
                MsgBox "Please fill in Return Parts Number to update!", vbOKOnly, "Error"
                txtnoreturnparts.SetFocus
                Else
                    If Mid(txtkode.Text, 5, 2) = Mid(txtnoreturnparts.Text, 6, 2) Then
                        If Not dgtempreturnparts.Col = 0 Then
                            adotemp.Recordset.AddNew
                            dgtempreturnparts.Col = 0
                            adotemp.Refresh
                        End If
                            adoproc.RecordSource = "Call proc_update_return_parts('" & txtnoreturnparts.Text & "', '" & txtreturnparts.Text & "', '" & txtremark.Text & "')"
                            adoproc.Refresh
                            If adoproc.Recordset.Fields(0).Value = "Return Parts Data Already Updated!" Then
                            txtupdate.Text = txtnoreturnparts.Text
                            a = MsgBox("Return Parts Data Updated! Do You Want To Reprint Updated Return Parts Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                            If a = vbYes Then
                                'print
                                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Add Return Parts Data"
                                Else
                                    MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Add Return Parts Data"
                            End If
                            cmdnew.Caption = "New Return Parts"
                            cmdedit.Enabled = True
                            cmdedit.Caption = "Update Return Parts"
                            cmddelete.Enabled = True
                            cmddeletepart.Enabled = True
                            txtnoreturnparts.Enabled = True
                            txtnoreturnparts.Text = ""
                            txtnoreturnparts.Text = txtupdate.Text
                            txtreturnparts.Enabled = False
                            txtcust.Enabled = False
                            txtpo.Enabled = False
                            txtremark.Enabled = False
                            dgtempreturnparts.Visible = False
                            dgreturnparts.Visible = True
                            dgdeletereturnparts.Visible = False
                            adoreturnparts.RecordSource = "select qty_return_parts as 'Qty_Return_Parts', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_return_parts inner join parts using(part_no) where no_return_parts = '" & txtupdate.Text & "'"
                            adoreturnparts.Refresh
                        Else: MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Error"
                        cmdedit_Click
                        End If
            Else: MsgBox "Update allowed on same period only!", vbOKOnly, "Error"
                    cmdedit_Click
                    End If
            End If
    End If
End Sub

Private Sub dgdeletereturnparts_AfterColEdit(ByVal ColIndex As Integer)
    If dgdeletereturnparts.Col = 0 Then
        adoproc.RecordSource = "select func_qty_return_delete('" & txtnoreturnparts.Text & "', '" & dgdeletereturnparts.Columns(0) & "'), func_res_pn('" & dgdeletereturnparts.Columns(0).Value & "'), func_description('" & dgdeletereturnparts.Columns(0) & "'), func_type('" & dgdeletereturnparts.Columns(0) & "'), func_manufacturer('" & dgdeletereturnparts.Columns(0) & "')"
        adoproc.Refresh
        If adoproc.Recordset.Fields(0).Value > 0 Then
            dgdeletereturnparts.Columns(1) = adoproc.Recordset.Fields(0).Value
            dgdeletereturnparts.Columns(2) = adoproc.Recordset.Fields(1).Value
            dgdeletereturnparts.Columns(3) = adoproc.Recordset.Fields(2).Value
            dgdeletereturnparts.Columns(4) = adoproc.Recordset.Fields(3).Value
            dgdeletereturnparts.Columns(5) = adoproc.Recordset.Fields(4).Value
            If Not dgdeletereturnparts.Columns(2) = "Parts Unknown" Then
                dgdeletereturnparts.Col = 3
                dgdeletereturnparts.Col = 4
                dgdeletereturnparts.Col = 5
            End If
            Else
                MsgBox "Part doesn't exist in return parts data! Please check Part Number and No Return Parts.", vbOKOnly, "Error"
                dgdeletereturnparts.Columns(1) = ""
                dgdeletereturnparts.Columns(2) = ""
                dgdeletereturnparts.Columns(3) = ""
                dgdeletereturnparts.Columns(4) = ""
                dgdeletereturnparts.Columns(5) = ""
                dgdeletereturnparts.Columns(0) = "0"
                dgdeletereturnparts.Col = 0
        End If
    End If
End Sub

Private Sub dgdeletereturnparts_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgdeletereturnparts.Col = 5 Then
            If Mid(txtkode.Text, 5, 2) = Mid(txtnoreturnparts.Text, 6, 2) Then
            a = MsgBox("Are You Sure Want To Delete This Part From Return Parts Transaction?", vbYesNo, "Delete Return Parts")
                If a = vbYes Then
                    If txtnoreturnparts.Text = "" Then
                        MsgBox "No Return Parts cannot be empty!", vbOKOnly, "Error"
                        txtnoreturnparts.Text = ""
                        txtnoreturnparts.SetFocus
                        Else
                    adoproc.RecordSource = "call proc_delete_return_parts_part('" & txtnoreturnparts.Text & "', '" & dgdeletereturnparts.Columns(0).Value & "')"
                    adoproc.Refresh
                    adotempdelete.Refresh
                    txtupdate.Text = txtnoreturnparts.Text
                    cmdnew.Caption = "New Return Parts"
                    cmdnew.Enabled = True
                    cmdedit.Caption = "Update Return Parts"
                    cmddelete.Enabled = True
                    cmddelete.Caption = "Delete Return Parts"
                    cmddeletepart.Caption = "Delete Return Parts (Some Parts)"
                    cmddeletepart.Enabled = True
                    txtnoreturnparts.Enabled = True
                    txtnoreturnparts.Text = txtupdate.Text
                    txtreturnparts.Enabled = False
                    txtcust.Enabled = False
                    txtpo.Enabled = False
                    txtremark.Enabled = False
                    dgtempreturnparts.Visible = False
                    dgreturnparts.Visible = True
                    dgdeletereturnparts.Visible = False
                    If Not dgdeletereturnparts.Col = 0 Then
                        adotempdelete.Recordset.AddNew
                        dgdeletereturnparts.Col = 0
                        adotempdelete.Refresh
                    End If
                    adoproc.RecordSource = "call proc_delete_temp_delete_return_parts()"
                    adoproc.Refresh
                    adotempdelete.Refresh
                    adoreturnparts.RecordSource = "select qty_return_parts as 'Qty_Return_Parts', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_return_parts inner join parts using(part_no) where no_return_parts = '" & txtupdate.Text & "'"
                    adoreturnparts.Refresh
                    a = MsgBox("Selected Return Parts Data Has Been Deleted! Do You Want To Reprint Updated Return Parts Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                    If a = vbYes Then
                        'print
                    End If
                    End If
                    ElseIf a = vbNo Then
                        cmdnew.Caption = "New Return Parts"
                        cmdnew.Enabled = True
                        cmdedit.Caption = "Update Return Parts"
                        cmddelete.Enabled = True
                        cmddelete.Caption = "Delete Return Parts"
                        cmddeletepart.Caption = "Delete Return Parts (Some Parts)"
                        cmddeletepart.Enabled = True
                        txtnoreturnparts.Enabled = True
                        txtnoreturnparts.Text = ""
                        txtnoreturnparts.SetFocus
                        txtreturnparts.Enabled = False
                        txtcust.Enabled = False
                        txtpo.Enabled = False
                        txtremark.Enabled = False
                        dgtempreturnparts.Visible = False
                        dgreturnparts.Visible = True
                        dgdeletereturnparts.Visible = False
                        If Not dgdeletereturnparts.Col = 0 Then
                            adotempdelete.Recordset.AddNew
                            dgdeletereturnparts.Col = 0
                            adotempdelete.Refresh
                        End If
                        adoproc.RecordSource = "call proc_delete_temp_delete_return_parts()"
                        adoproc.Refresh
                        adotempdelete.Refresh
                        adoreturnparts.RecordSource = "select qty_return_parts as 'Qty_Return_Parts', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_return_parts inner join parts using(part_no) where no_return_parts = '" & txtnoreturnparts.Text & "'"
                        adoreturnparts.Refresh
                End If
                Else: MsgBox "Delete allowed for same period only!", vbOKOnly, "Error"
                adotempdelete.Recordset.AddNew
                adotempdelete.Refresh
                cmdedit_Click
                End If
    End If
    End If
End Sub

Private Sub dgtempreturnparts_AfterColEdit(ByVal ColIndex As Integer)
    If dgtempreturnparts.Col = 0 Then
        If dgtempreturnparts.Columns(0).Value < 1 Then
            MsgBox "Qty Should Be More than 0", vbOKOnly, "Error"
            Else
                qty = dgtempreturnparts.Columns(0).Value
                dgtempreturnparts.Col = 1
        End If
        ElseIf dgtempreturnparts.Col = 1 Then
            adoproc.RecordSource = "select func_res_pn('" & dgtempreturnparts.Columns(1) & "'), func_description('" & dgtempreturnparts.Columns(1) & "'), func_type('" & dgtempreturnparts.Columns(1) & "'), func_manufacturer('" & dgtempreturnparts.Columns(1) & "'), func_qty_book_out('" & dgtempreturnparts.Columns(1) & "', '" & txtcust.Text & "', '" & txtpo.Text & "'), func_qty_return('" & dgtempreturnparts.Columns(1) & "', '" & txtcust.Text & "', '" & txtpo.Text & "')"
            adoproc.Refresh
            dgtempreturnparts.Columns(2) = adoproc.Recordset.Fields(0).Value
            dgtempreturnparts.Columns(3) = adoproc.Recordset.Fields(1).Value
            dgtempreturnparts.Columns(4) = adoproc.Recordset.Fields(2).Value
            dgtempreturnparts.Columns(5) = adoproc.Recordset.Fields(3).Value
            'If adoproc.Recordset.Fields(4).Value = 0 Then
                'bo = 0
                'Else
                    bo = adoproc.Recordset.Fields(4).Value
            'End If
            'If adoproc.Recordset.Fields(5).Value = 0 Then
                'rt = 0
                'Else
                    rt = adoproc.Recordset.Fields(5).Value
            'End If
            available = bo - rt
            txtavailable = available
            If Not dgtempreturnparts.Columns(2) = "Parts Unknown" Then
                dgtempreturnparts.Col = 3
                dgtempreturnparts.Col = 4
                dgtempreturnparts.Col = 5
            End If
            If available > 0 Then
                If available < qty Then
                    MsgBox "Return qty cannot be larger than Book Out qty, available Return qty is '" & available & "'", vbOKOnly, "Error"
                    dgtempreturnparts.Columns(1).Value = ""
                    dgtempreturnparts.Columns(2) = ""
                    dgtempreturnparts.Columns(3) = ""
                    dgtempreturnparts.Columns(4) = ""
                    dgtempreturnparts.Columns(5) = ""
                    dgtempreturnparts.Columns(0) = "0"
                    dgtempreturnparts.Col = 0
                End If
                Else
                    MsgBox "Book Out transaction not available to Return", vbOKOnly, "Error"
                    dgtempreturnparts.Columns(1).Value = ""
                    dgtempreturnparts.Columns(2) = ""
                    dgtempreturnparts.Columns(3) = ""
                    dgtempreturnparts.Columns(4) = ""
                    dgtempreturnparts.Columns(5) = ""
                    dgtempreturnparts.Columns(0) = "0"
                    dgtempreturnparts.Col = 0
            End If
    End If
End Sub

Private Sub dgtempreturnparts_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgtempreturnparts.Col = 5 Then
            adoproc.RecordSource = "select * from temp_return_parts where Part_Number = '" & dgtempreturnparts.Columns(1).Value & "'"
            adoproc.Refresh
            If Not adoproc.Recordset.EOF Then
                MsgBox "Not allowed to input double part number, please check", vbOKOnly, "Error"
                dgtempreturnparts.Columns(1).Value = ""
                dgtempreturnparts.Columns(2) = ""
                dgtempreturnparts.Columns(3) = ""
                dgtempreturnparts.Columns(4) = ""
                dgtempreturnparts.Columns(5) = ""
                dgtempreturnparts.Columns(0) = "0"
                dgtempreturnparts.Col = 0
            Else
            adotemp.Recordset.AddNew
            dgtempreturnparts.Col = 0
            End If
    End If
    End If
End Sub

Private Sub dtfrom_Change()
    adosearch.RecordSource = "select no_return_parts as 'No Return Parts', return_parts as 'Return Parts', date_return_parts as 'Date Return Parts', qty_return_parts as 'Qty Return Parts', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark' from d_return_parts inner join return_parts using(no_return_parts) inner join parts using(part_no) where no_return_parts like '" & txtsearchnomor.Text & "' and return_parts like '" & txtsearchreturnparts.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_return_parts between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub dtto_Change()
    adosearch.RecordSource = "select no_return_parts as 'No Return Parts', return_parts as 'Return Parts', date_return_parts as 'Date Return Parts', qty_return_parts as 'Qty Return Parts', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark' from d_return_parts inner join return_parts using(no_return_parts) inner join parts using(part_no) where no_return_parts like '" & txtsearchnomor.Text & "' and return_parts like '" & txtsearchreturnparts.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_return_parts between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
    
    txtkode.Text = Format$(Date, "YYYYMMDD")
    txtdate.Text = Date
    txtdatereturnparts.Text = Format$(Date, "DD-MM-YYYY")
    
    adosearch.ConnectionString = s
    adosearch.CommandType = adCmdText
    
    adoproc.ConnectionString = s
    adoproc.CommandType = adCmdText
    
    adono.ConnectionString = s
    adono.CommandType = adCmdText
    
    adotemp.ConnectionString = s
    adotemp.CommandType = adCmdText
    adotemp.RecordSource = "select * from temp_return_parts"
    adotemp.Refresh
    
    adotempdelete.ConnectionString = s
    adotempdelete.CommandType = adCmdText
    adotempdelete.RecordSource = "select * from temp_delete_return_parts"
    adotempdelete.Refresh
    
    adoreturnparts.ConnectionString = s
    adoreturnparts.CommandType = adCmdText
    adoreturnparts.RecordSource = "select qty_return_parts as 'Qty_Return_Parts', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_return_parts inner join parts using(part_no) where no_return_parts = '" & txtnoreturnparts.Text & "'"
    adoreturnparts.Refresh
    
    adouser.ConnectionString = s
    adouser.CommandType = adCmdText
    adouser.RecordSource = "select initial from user where user_name = '" & Mid(frmmainmenu.Caption, 41, 5) & "'"
    adouser.Refresh
    txtuser.Text = adouser.Recordset.Fields(0).Value
    
    dtfrom.Value = Date
    dtto.Value = Date
    txtsearchnomor.Text = "%"
    txtsearchreturnparts.Text = "%"
    txtsearchpo.Text = "%"
    txtsearchcustomer.Text = "%"
    txtsearchparts.Text = "%"
    txtsearchremark.Text = "%"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    adoproc.RecordSource = "call proc_delete_temp_return_parts()"
    adoproc.Refresh
    adotemp.Refresh
End Sub

Private Sub optsearch_Click(Index As Integer)
    Select Case Index
        Case 0:
            txtsearchnomor.Visible = True
            txtsearchcustomer.Visible = False
            txtsearchpo.Visible = False
            txtsearchremark.Visible = False
            txtsearchparts.Visible = False
            txtsearchnomor.SetFocus
        Case 1:
            txtsearchnomor.Visible = False
            txtsearchcustomer.Visible = True
            txtsearchpo.Visible = False
            txtsearchremark.Visible = False
            txtsearchparts.Visible = False
            txtsearchcustomer.SetFocus
        Case 2:
            txtsearchnomor.Visible = False
            txtsearchcustomer.Visible = False
            txtsearchpo.Visible = True
            txtsearchremark.Visible = False
            txtsearchparts.Visible = False
            txtsearchpo.SetFocus
        Case 3:
            txtsearchnomor.Visible = False
            txtsearchcustomer.Visible = False
            txtsearchpo.Visible = False
            txtsearchremark.Visible = True
            txtsearchparts.Visible = False
            txtsearchremark.SetFocus
        Case 4:
            txtsearchnomor.Visible = False
            txtsearchcustomer.Visible = False
            txtsearchpo.Visible = False
            txtsearchremark.Visible = False
            txtsearchparts.Visible = True
            txtsearchparts.SetFocus
    End Select
End Sub


Private Sub txtcust_GotFocus()
    txtcust.BackColor = &HC0FFFF
End Sub

Private Sub txtcust_LostFocus()
    txtcust.BackColor = &HFFFFFF
End Sub

Private Sub txtnoreturnparts_Change()
    adoproc.RecordSource = "select * from return_parts where no_return_parts = '" & txtnoreturnparts.Text & "'"
    adoproc.Refresh
    If Not adoproc.Recordset.EOF Then
        txtreturnparts.Text = adoproc.Recordset.Fields(1).Value
        txtdatereturnparts.Text = Format$(adoproc.Recordset.Fields(2).Value, "DD-MM-YYYY")
        txtcust.Text = adoproc.Recordset.Fields(4).Value
        txtpo.Text = adoproc.Recordset.Fields(5).Value
        txtremark.Text = adoproc.Recordset.Fields(6).Value
        txtini.Text = adoproc.Recordset.Fields(7).Value
        'dgreturnparts.Visible = True
        'dgtempreturnparts.Visible = False
        adoreturnparts.RecordSource = "select qty_return_parts as 'Qty_Return_Parts', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_return_parts inner join parts using(part_no) where no_return_parts = '" & txtnoreturnparts.Text & "'"
        adoreturnparts.Refresh
        Else
            txtreturnparts.Text = ""
            txtdatereturnparts.Text = ""
            txtcust.Text = ""
            txtpo.Text = ""
            txtremark.Text = ""
            txtini.Text = ""
            adoreturnparts.RecordSource = "select qty_return_parts as 'Qty_Return_Parts', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_return_parts inner join parts using(part_no) where no_return_parts = ''"
            adoreturnparts.Refresh
    End If
    
End Sub

Private Sub txtnoreturnparts_GotFocus()
    txtnoreturnparts.BackColor = &HC0FFFF
End Sub

Private Sub txtnoreturnparts_LostFocus()
    txtnoreturnparts.BackColor = &HFFFFFF
End Sub

Private Sub txtpo_GotFocus()
    txtpo.BackColor = &HC0FFFF
End Sub

Private Sub txtpo_LostFocus()
    txtpo.BackColor = &HFFFFFF
End Sub

Private Sub txtremark_GotFocus()
    txtremark.BackColor = &HC0FFFF
End Sub

Private Sub txtremark_LostFocus()
    txtremark.BackColor = &HFFFFFF
End Sub

Private Sub txtreturnparts_GotFocus()
    txtreturnparts.BackColor = &HC0FFFF
End Sub

Private Sub txtreturnparts_LostFocus()
    txtreturnparts.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchremark_GotFocus()
    txtsearchremark.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchremark_LostFocus()
    txtsearchremark.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchparts_GotFocus()
    txtsearchparts.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchparts_LostFocus()
    txtsearchparts.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchcustomer_GotFocus()
    txtsearchcustomer.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchcustomer_LostFocus()
    txtsearchcustomer.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchpo_GotFocus()
    txtsearchpo.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchpo_LostFocus()
    txtsearchpo.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchnomor_GotFocus()
    txtsearchnomor.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchnomor_LostFocus()
    txtsearchnomor.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchreturnparts_GotFocus()
    txtsearchreturnparts.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchreturnparts_LostFocus()
    txtsearchreturnparts.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchnomor_Change()
    adosearch.RecordSource = "select no_return_parts as 'No Return Parts', return_parts as 'Return Parts', date_return_parts as 'Date Return Parts', qty_return_parts as 'Qty Return Parts', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark' from d_return_parts inner join return_parts using(no_return_parts) inner join parts using(part_no) where no_return_parts like '" & txtsearchnomor.Text & "' and return_parts like '" & txtsearchreturnparts.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_return_parts between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchparts_Change()
    adosearch.RecordSource = "select no_return_parts as 'No Return Parts', return_parts as 'Return Parts', date_return_parts as 'Date Return Parts', qty_return_parts as 'Qty Return Parts', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark' from d_return_parts inner join return_parts using(no_return_parts) inner join parts using(part_no) where no_return_parts like '" & txtsearchnomor.Text & "' and return_parts like '" & txtsearchreturnparts.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_return_parts between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchpo_Change()
    adosearch.RecordSource = "select no_return_parts as 'No Return Parts', return_parts as 'Return Parts', date_return_parts as 'Date Return Parts', qty_return_parts as 'Qty Return Parts', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark' from d_return_parts inner join return_parts using(no_return_parts) inner join parts using(part_no) where no_return_parts like '" & txtsearchnomor.Text & "' and return_parts like '" & txtsearchreturnparts.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_return_parts between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchremark_Change()
    adosearch.RecordSource = "select no_return_parts as 'No Return Parts', return_parts as 'Return Parts', date_return_parts as 'Date Return Parts', qty_return_parts as 'Qty Return Parts', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark' from d_return_parts inner join return_parts using(no_return_parts) inner join parts using(part_no) where no_return_parts like '" & txtsearchnomor.Text & "' and return_parts like '" & txtsearchreturnparts.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_return_parts between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchcustomer_Change()
    adosearch.RecordSource = "select no_return_parts as 'No Return Parts', return_parts as 'Return Parts', date_return_parts as 'Date Return Parts', qty_return_parts as 'Qty Return Parts', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark' from d_return_parts inner join return_parts using(no_return_parts) inner join parts using(part_no) where no_return_parts like '" & txtsearchnomor.Text & "' and return_parts like '" & txtsearchreturnparts.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_return_parts between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub


Private Sub txtsearchreturnparts_Change()
    adosearch.RecordSource = "select no_return_parts as 'No Return Parts', return_parts as 'Return Parts', date_return_parts as 'Date Return Parts', qty_return_parts as 'Qty Return Parts', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark' from d_return_parts inner join return_parts using(no_return_parts) inner join parts using(part_no) where no_return_parts like '" & txtsearchnomor.Text & "' and return_parts like '" & txtsearchreturnparts.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_return_parts between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub
