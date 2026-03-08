VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmbookout 
   BackColor       =   &H00FFFFFF&
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - BOOK OUT"
   ClientHeight    =   14670
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   19080
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   14670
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
      TabIndex        =   44
      Top             =   960
      Visible         =   0   'False
      Width           =   1935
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
      TabIndex        =   26
      Top             =   0
      Visible         =   0   'False
      Width           =   495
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
      TabIndex        =   25
      Top             =   600
      Visible         =   0   'False
      Width           =   1575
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
      TabIndex        =   24
      Top             =   600
      Visible         =   0   'False
      Width           =   1335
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
      TabIndex        =   23
      Top             =   0
      Visible         =   0   'False
      Width           =   1935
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
      TabIndex        =   27
      Top             =   960
      Width           =   18645
      _ExtentX        =   32888
      _ExtentY        =   22886
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   617
      BackColor       =   13455
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Book Out"
      TabPicture(0)   =   "frmbookout.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label14"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label13"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label12"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label10"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label9"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label7"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label6"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label5"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label4"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label3"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label2"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label8"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label15"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label16"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Label17"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label18"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "shape"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Label11"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label28"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "dgdeletebookoutparts"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "dgtempbookout"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "adoproc"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "dgbookout"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "txtcust"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "txtini"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtremark"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtpo"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtbookout"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "txtnobookout"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "cmdnew"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "cmdedit"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "cmddelete"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "txtdatebookout"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "adobookout"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "adotemp"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "cmddeletepart"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "cmbtype"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "adocontract"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "cmbdel"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).ControlCount=   39
      TabCaption(1)   =   "Search Book Out"
      TabPicture(1)   =   "frmbookout.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Label24"
      Tab(1).Control(1)=   "Label23"
      Tab(1).Control(2)=   "Label22"
      Tab(1).Control(3)=   "Label21"
      Tab(1).Control(4)=   "Label20"
      Tab(1).Control(5)=   "Label19"
      Tab(1).Control(6)=   "Label25"
      Tab(1).Control(7)=   "Label26"
      Tab(1).Control(8)=   "Label27"
      Tab(1).Control(9)=   "Label29"
      Tab(1).Control(10)=   "dtto"
      Tab(1).Control(11)=   "dtfrom"
      Tab(1).Control(12)=   "dgsearch"
      Tab(1).Control(13)=   "adosearch"
      Tab(1).Control(14)=   "txtsearchparts"
      Tab(1).Control(15)=   "txtsearchremark"
      Tab(1).Control(16)=   "txtsearchpo"
      Tab(1).Control(17)=   "txtsearchcustomer"
      Tab(1).Control(18)=   "txtsearchnomor"
      Tab(1).Control(19)=   "txtsearchbookout"
      Tab(1).ControlCount=   20
      Begin VB.TextBox txtsearchbookout 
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
         TabIndex        =   58
         Top             =   1080
         Width           =   1935
      End
      Begin VB.ComboBox cmbdel 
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
         Height          =   390
         ItemData        =   "frmbookout.frx":0038
         Left            =   16320
         List            =   "frmbookout.frx":0051
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   2160
         Width           =   2055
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
      Begin MSAdodcLib.Adodc adocontract 
         Height          =   330
         Left            =   240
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
      Begin VB.ComboBox cmbtype 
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
         Height          =   390
         ItemData        =   "frmbookout.frx":009D
         Left            =   12120
         List            =   "frmbookout.frx":00AD
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   2160
         Width           =   2055
      End
      Begin VB.CommandButton cmddeletepart 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Delete Book Out Parts"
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
      Begin MSAdodcLib.Adodc adobookout 
         Height          =   375
         Left            =   240
         Top             =   7440
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   661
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
      Begin VB.TextBox txtdatebookout 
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
         TabIndex        =   1
         Top             =   720
         Width           =   1695
      End
      Begin VB.CommandButton cmddelete 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Delete Book Out"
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
      Begin VB.CommandButton cmdedit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Add Book Out Data"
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
      Begin VB.CommandButton cmdnew 
         BackColor       =   &H00FFFFFF&
         Caption         =   "New Book Out"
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
      Begin VB.TextBox txtnobookout 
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
         TabIndex        =   0
         Top             =   720
         Width           =   1935
      End
      Begin VB.TextBox txtbookout 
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
         TabIndex        =   2
         Top             =   1200
         Width           =   1935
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
         TabIndex        =   4
         Top             =   2160
         Width           =   1935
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
         TabIndex        =   7
         Top             =   2640
         Width           =   7695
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
         TabIndex        =   28
         Top             =   2640
         Width           =   495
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
         TabIndex        =   3
         Top             =   1680
         Width           =   15615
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
         Bindings        =   "frmbookout.frx":00D5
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
      Begin MSDataGridLib.DataGrid dgbookout 
         Bindings        =   "frmbookout.frx":00ED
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
         Top             =   7800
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
      Begin MSDataGridLib.DataGrid dgtempbookout 
         Bindings        =   "frmbookout.frx":0106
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
      Begin MSDataGridLib.DataGrid dgdeletebookoutparts 
         Bindings        =   "frmbookout.frx":011C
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
         Format          =   67960833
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
         Format          =   67960833
         CurrentDate     =   41198
         MinDate         =   32874
      End
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Book Out :"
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
         TabIndex        =   59
         Top             =   1125
         Width           =   1935
      End
      Begin VB.Label Label28 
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
         Left            =   16200
         TabIndex        =   57
         Top             =   2205
         Width           =   135
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Delivery Type"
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
         Left            =   14520
         TabIndex        =   56
         Top             =   2205
         Width           =   1695
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Search Book Out"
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
         TabIndex        =   55
         Top             =   645
         Width           =   2055
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "No. Book Out :"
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
         TabIndex        =   54
         Top             =   645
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
         TabIndex        =   53
         Top             =   1605
         Width           =   2415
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
         TabIndex        =   52
         Top             =   2085
         Width           =   1935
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
         TabIndex        =   51
         Top             =   2580
         Width           =   1935
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Book Out Remark :"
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
         Left            =   -72840
         TabIndex        =   50
         Top             =   3060
         Width           =   2175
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
         TabIndex        =   48
         Top             =   645
         Width           =   1935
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
         TabIndex        =   47
         Top             =   1140
         Width           =   495
      End
      Begin VB.Shape shape 
         BackColor       =   &H000000FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00000000&
         BorderStyle     =   0  'Transparent
         Height          =   255
         Left            =   4800
         Shape           =   3  'Circle
         Top             =   2200
         Width           =   375
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Contract Type"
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
         Left            =   10320
         TabIndex        =   46
         Top             =   2205
         Width           =   1695
      End
      Begin VB.Label Label17 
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
         Left            =   12000
         TabIndex        =   45
         Top             =   2205
         Width           =   135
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
         TabIndex        =   43
         Top             =   765
         Width           =   135
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Date Book Out"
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
         TabIndex        =   42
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
         TabIndex        =   40
         Top             =   765
         Width           =   135
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "No Book Out"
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
         TabIndex        =   39
         Top             =   765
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
         TabIndex        =   38
         Top             =   1245
         Width           =   135
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Book Out"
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
         TabIndex        =   37
         Top             =   1245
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
         TabIndex        =   36
         Top             =   1725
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
         TabIndex        =   35
         Top             =   1725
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
         TabIndex        =   34
         Top             =   2205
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
         TabIndex        =   33
         Top             =   2205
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
         TabIndex        =   32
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
         TabIndex        =   31
         Top             =   2685
         Width           =   2295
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
         TabIndex        =   30
         Top             =   2685
         Width           =   135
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
         TabIndex        =   29
         Top             =   2685
         Width           =   975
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
   Begin VB.Line Line1 
      BorderWidth     =   5
      X1              =   240
      X2              =   18840
      Y1              =   840
      Y2              =   840
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "B O O K   O U T"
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
      TabIndex        =   41
      Top             =   0
      Width           =   18255
   End
End
Attribute VB_Name = "frmbookout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim stock, qty As Integer

Private Sub cmbtype_GotFocus()
    cmbtype.BackColor = &HC0FFFF
End Sub

Private Sub cmbtype_LostFocus()
    cmbtype.BackColor = &HFFFFFF
End Sub

Private Sub cmddelete_Click()
    If cmddelete.Caption = "Delete Book Out" Then
        cmdnew.Enabled = False
        txtnobookout.Text = ""
        txtnobookout.SetFocus
        cmdedit.Enabled = True
        cmdedit.Caption = "Cancel"
        cmddelete.Caption = "Delete"
        cmddeletepart.Enabled = False
        dgtempbookout.Visible = False
        dgbookout.Visible = True
        dgdeletebookoutparts.Visible = False
        ElseIf cmddelete.Caption = "Delete" Then
            cmdnew.Enabled = True
            cmdedit.Caption = "Add Book Out Data"
            cmddelete.Caption = "Delete Book Out"
            cmddeletepart.Enabled = True
            cmbtype.Enabled = False
            cmbdel.Enabled = False
            dgtempbookout.Visible = False
            dgbookout.Visible = True
            dgdeletebookoutparts.Visible = False
            adoproc.RecordSource = "select * from book_out where no_book_out = '" & txtnobookout.Text & "'"
            adoproc.Refresh
            If Not adoproc.Recordset.EOF Then
                adoproc.RecordSource = "call proc_delete_book_out('" & txtnobookout.Text & "')"
                adoproc.Refresh
                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Message"
                Else
                    MsgBox "Book Out Data Does Not Exist!", vbOKOnly, "Error"
            End If
            txtnobookout.Text = ""
            txtnobookout.SetFocus
    End If
End Sub

Private Sub cmddeletepart_Click()
        cmddeletepart.Enabled = False
        cmddelete.Enabled = False
        cmdedit.Caption = "Cancel"
        cmdnew.Enabled = False
        txtnobookout.Enabled = True
        txtnobookout.Text = ""
        txtnobookout.SetFocus
        txtbookout.Enabled = False
        txtcust.Enabled = False
        txtpo.Enabled = False
        txtremark.Enabled = False
        dgtempbookout.Visible = False
        dgbookout.Visible = False
        dgdeletebookoutparts.Visible = True
        adotempdelete.Refresh
        adotempdelete.Recordset.AddNew
End Sub

Private Sub cmdedit_Click()
    If cmdedit.Caption = "Cancel" Then
        cmdnew.Caption = "New Book Out"
        cmdnew.Enabled = True
        cmdedit.Caption = "Add Book Out Data"
        cmddelete.Enabled = True
        cmddelete.Caption = "Delete Book Out"
        cmddeletepart.Enabled = True
        txtnobookout.Enabled = True
        txtnobookout.Text = ""
        txtnobookout.SetFocus
        txtbookout.Enabled = False
        txtcust.Enabled = False
        txtpo.Enabled = False
        txtremark.Enabled = False
        dgtempbookout.Visible = False
        dgbookout.Visible = True
        dgdeletebookoutparts.Visible = False
        adoproc.RecordSource = "call proc_delete_temp_book_out()"
        adoproc.Refresh
        adoproc.RecordSource = "call proc_delete_temp_delete_book_out()"
        adoproc.Refresh
        adotemp.Refresh
        adotempdelete.Refresh
        adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = '" & txtnobookout.Text & "'"
        adobookout.Refresh
        cmbtype.Enabled = False
        cmbdel.Enabled = False
        ElseIf cmdedit.Caption = "Add Book Out Data" Then
            cmdnew.Caption = "Update"
            cmdnew.Enabled = True
            cmdedit.Caption = "Cancel"
            cmdedit.Enabled = True
            cmddelete.Enabled = False
            cmddeletepart.Enabled = False
            txtnobookout.Text = ""
            txtnobookout.SetFocus
            txtbookout.Enabled = True
            txtcust.Enabled = True
            txtpo.Enabled = True
            txtremark.Enabled = True
            dgtempbookout.Visible = True
            dgbookout.Visible = False
            dgdeletebookoutparts.Visible = False
            adoproc.RecordSource = "call proc_delete_temp_book_out()"
            adoproc.Refresh
            adotemp.Refresh
            adotemp.RecordSource = "select * from temp_book_out"
            adotemp.Refresh
            adotemp.Recordset.AddNew
            cmbtype.Enabled = True
            cmbdel.Enabled = True
    End If
End Sub

Private Sub cmdnew_Click()
    If cmdnew.Caption = "New Book Out" Then
        cmdnew.Caption = "Save"
        txtnobookout.Text = ""
        txtnobookout.SetFocus
        txtbookout.Enabled = True
        txtcust.Enabled = True
        txtpo.Enabled = True
        txtremark.Enabled = True
        cmbdel.Enabled = True
        cmdedit.Enabled = True
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        cmddeletepart.Enabled = False
        dgtempbookout.Visible = True
        dgbookout.Visible = False
        dgdeletebookoutparts.Visible = False
        adono.RecordSource = "call proc_new_no_book_out('" & txtkode.Text & "')"
        adono.Refresh
        txtnomor.Text = adono.Recordset.Fields(0).Value
        txtnobookout.Text = adono.Recordset.Fields(0).Value
        txtnobookout.Enabled = False
        txtdatebookout.Text = Format$(Date, "DD-MM-YYYY")
        txtini.Text = txtuser.Text
        adoproc.RecordSource = "call proc_delete_temp_book_out()"
        adoproc.Refresh
        adotemp.Refresh
        adotemp.RecordSource = "select * from temp_book_out"
        adotemp.Refresh
        adotemp.Recordset.AddNew
        ElseIf cmdnew.Caption = "Save" Then
            If cmbtype.Enabled = True Then
            C = MsgBox("Already select Contract Type?", vbYesNo, "Alert")
            If C = vbNo Then
                cmbtype.SetFocus
                ElseIf C = vbYes Then
                    If txtcust.Text = "" Then
                MsgBox "Customer Cannot be Empty!", vbOKOnly, "Error"
                txtcust.SetFocus
                Else
                    If Not dgtempbookout.Col = 0 Then
                        adotemp.Recordset.AddNew
                        dgtempbookout.Col = 0
                        adotemp.Refresh
                    End If
                        adoproc.RecordSource = "Call proc_insert_book_out('" & txtnobookout.Text & "', '" & txtbookout.Text & "', '" & txtcust.Text & "', '" & txtpo.Text & "', '" & cmbdel.Text & "', '" & txtremark.Text & "', '" & txtuser.Text & "')"
                        adoproc.Refresh
                        adocontract.RecordSource = "Call proc_insert_customer_contract('" & txtpo.Text & "', '" & txtcust.Text & "', '" & cmbtype.Text & "', '" & txtremark.Text & "')"
                        adocontract.Refresh
                        txtupdate.Text = txtnobookout.Text
                        a = MsgBox("Do You Want To Print Book Out Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                            If a = vbYes Then
                                'print
                                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert Book Out Data"
                                ElseIf a = vbNo Then
                                    MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert Book Out Data"
                            End If
                        cmdnew.Caption = "New Book Out"
                        cmdedit.Enabled = True
                        cmdedit.Caption = "Add Book Out Data"
                        cmddelete.Enabled = True
                        cmddeletepart.Enabled = True
                        cmbdel.Enabled = False
                        txtnobookout.Enabled = True
                        txtnobookout.Text = ""
                        txtnobookout.Text = txtupdate.Text
                        txtbookout.Enabled = False
                        txtcust.Enabled = False
                        txtpo.Enabled = False
                        txtremark.Enabled = False
                        dgtempbookout.Visible = False
                        dgbookout.Visible = True
                    dgdeletebookoutparts.Visible = False
                    adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = '" & txtupdate.Text & "'"
                    adobookout.Refresh
            End If
            End If
            ElseIf cmbtype.Enabled = False Then
            If txtcust.Text = "" Then
                MsgBox "Customer Cannot be Empty!", vbOKOnly, "Error"
                txtcust.SetFocus
                Else
                    If Not dgtempbookout.Col = 0 Then
                        adotemp.Recordset.AddNew
                        dgtempbookout.Col = 0
                        adotemp.Refresh
                    End If
                        adoproc.RecordSource = "Call proc_insert_book_out('" & txtnobookout.Text & "', '" & txtbookout.Text & "', '" & txtcust.Text & "', '" & txtpo.Text & "', '" & cmbdel.Text & "', '" & txtremark.Text & "', '" & txtuser.Text & "')"
                        adoproc.Refresh
                        txtupdate.Text = txtnobookout.Text
                        a = MsgBox("Do You Want To Print Book Out Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                            If a = vbYes Then
                                'print
                                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert Book Out Data"
                                ElseIf a = vbNo Then
                                    MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert Book Out Data"
                            End If
                        cmdnew.Caption = "New Book Out"
                        cmdedit.Enabled = True
                        cmdedit.Caption = "Add Book Out Data"
                        cmddelete.Enabled = True
                        cmddeletepart.Enabled = True
                        cmbdel.Enabled = False
                        txtnobookout.Enabled = True
                        txtnobookout.Text = ""
                        txtnobookout.Text = txtupdate.Text
                        txtbookout.Enabled = False
                        txtcust.Enabled = False
                        txtpo.Enabled = False
                        txtremark.Enabled = False
                        dgtempbookout.Visible = False
                        dgbookout.Visible = True
                    dgdeletebookoutparts.Visible = False
                    adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = '" & txtupdate.Text & "'"
                    adobookout.Refresh
                    End If
            End If
            ElseIf cmdnew.Caption = "Update" Then
                If txtnobookout.Text = "" Then
                MsgBox "Please fill in Book Out Number to update!", vbOKOnly, "Error"
                txtnobookout.SetFocus
                Else
                    If Mid(txtkode.Text, 5, 2) = Mid(txtnobookout.Text, 6, 2) Then
                        If Not dgtempbookout.Col = 0 Then
                            adotemp.Recordset.AddNew
                            dgtempbookout.Col = 0
                            adotemp.Refresh
                        End If
                            adoproc.RecordSource = "Call proc_update_book_out('" & txtnobookout.Text & "', '" & txtbookout.Text & "', '" & txtcust.Text & "', '" & txtpo.Text & "', '" & cmbtype.Text & "', '" & cmbdel.Text & "', '" & txtremark.Text & "')"
                            adoproc.Refresh
                            If adoproc.Recordset.Fields(0).Value = "Book Out Data Already Updated!" Then
                            txtupdate.Text = txtnobookout.Text
                            a = MsgBox("Book Out Data Updated! Do You Want To Reprint Updated Book Out Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                            If a = vbYes Then
                                'print
                                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Add Book Out Data"
                                Else
                                    MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Add Book Out Data"
                            End If
                            cmdnew.Caption = "New Book Out"
                            cmdedit.Enabled = True
                            cmdedit.Caption = "Add Book Out Data"
                            cmddelete.Enabled = True
                            cmddeletepart.Enabled = True
                            txtnobookout.Enabled = True
                            txtnobookout.Text = txtupdate.Text
                            txtbookout.Enabled = False
                            txtcust.Enabled = False
                            txtpo.Enabled = False
                            txtremark.Enabled = False
                            dgtempbookout.Visible = False
                            dgbookout.Visible = True
                            dgdeletebookoutparts.Visible = False
                            adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = '" & txtupdate.Text & "'"
                            adobookout.Refresh
                        Else: MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Error"
                        cmdedit_Click
                        End If
            Else: MsgBox "Update allowed on same period only!", vbOKOnly, "Error"
                    cmdedit_Click
                    End If
            End If
    End If
End Sub


Private Sub dgdeletebookoutparts_AfterColEdit(ByVal ColIndex As Integer)
    If dgdeletebookoutparts.Col = 0 Then
        adoproc.RecordSource = "select func_qty_book_out_delete('" & txtnobookout.Text & "', '" & dgdeletebookoutparts.Columns(0) & "'), func_res_pn('" & dgdeletebookoutparts.Columns(0).Value & "'), func_description('" & dgdeletebookoutparts.Columns(0) & "'), func_type('" & dgdeletebookoutparts.Columns(0) & "'), func_manufacturer('" & dgdeletebookoutparts.Columns(0) & "')"
        adoproc.Refresh
        If adoproc.Recordset.Fields(0).Value > 0 Then
            dgdeletebookoutparts.Columns(1) = adoproc.Recordset.Fields(0).Value
            dgdeletebookoutparts.Columns(2) = adoproc.Recordset.Fields(1).Value
            dgdeletebookoutparts.Columns(3) = adoproc.Recordset.Fields(2).Value
            dgdeletebookoutparts.Columns(4) = adoproc.Recordset.Fields(3).Value
            dgdeletebookoutparts.Columns(5) = adoproc.Recordset.Fields(4).Value
            If Not dgdeletebookoutparts.Columns(2) = "Parts Unknown" Then
                dgdeletebookoutparts.Col = 3
                dgdeletebookoutparts.Col = 4
                dgdeletebookoutparts.Col = 5
            End If
            Else
                MsgBox "Part doesn't exist in book out data! Please check Part Number and No Book Out.", vbOKOnly, "Error"
                dgdeletebookoutparts.Columns(1) = ""
                dgdeletebookoutparts.Columns(2) = ""
                dgdeletebookoutparts.Columns(3) = ""
                dgdeletebookoutparts.Columns(4) = ""
                dgdeletebookoutparts.Columns(5) = ""
                dgdeletebookoutparts.Columns(0) = "0"
                dgdeletebookoutparts.Col = 0
        End If
    End If
End Sub

Private Sub dgdeletebookoutparts_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgdeletebookoutparts.Col = 5 Then
            If Mid(txtkode.Text, 5, 2) = Mid(txtnobookout.Text, 6, 2) Then
            a = MsgBox("Are You Sure Want To Delete This Part From Book Out Transaction?", vbYesNo, "Delete Book Out Parts")
                If a = vbYes Then
                    If txtnobookout.Text = "" Then
                        MsgBox "No Book Out cannot be empty!", vbOKOnly, "Error"
                        txtnobookout.Text = ""
                        txtnobookout.SetFocus
                        Else
                    adoproc.RecordSource = "call proc_delete_book_out_part('" & txtnobookout.Text & "', '" & dgdeletebookoutparts.Columns(0).Value & "')"
                    adoproc.Refresh
                    adotempdelete.Refresh
                    txtupdate.Text = txtnobookout.Text
                    cmdnew.Caption = "New Book Out"
                    cmdnew.Enabled = True
                    cmdedit.Caption = "Add Book Out Data"
                    cmddelete.Enabled = True
                    cmddelete.Caption = "Delete Book Out"
                    cmddeletepart.Caption = "Delete Book Out Parts"
                    cmddeletepart.Enabled = True
                    txtnobookout.Enabled = True
                    txtnobookout.Text = txtupdate.Text
                    txtbookout.Enabled = False
                    txtcust.Enabled = False
                    txtpo.Enabled = False
                    txtremark.Enabled = False
                    'If Not dgdeletebookoutparts.Col = 0 Then
                     '   adotempdelete.Recordset.AddNew
                     '   dgdeletebookoutparts.Col = 0
                     '   adotempdelete.Refresh
                    'End If
                    dgtempbookout.Visible = False
                    dgbookout.Visible = True
                    dgdeletebookoutparts.Visible = False
                    adoproc.RecordSource = "call proc_delete_temp_delete_book_out()"
                    adoproc.Refresh
                    adotempdelete.Refresh
                    adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = '" & txtupdate.Text & "'"
                    adobookout.Refresh
                    a = MsgBox("Selected Book Out Data Has Been Deleted! Do You Want To Reprint Updated Book Out Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                    If a = vbYes Then
                        'print
                        If Not dgdeletebookoutparts.Col = 0 Then
                            adotempdelete.Recordset.AddNew
                            dgdeletebookoutparts.Col = 0
                            adotempdelete.Refresh
                        End If
                    End If
                    End If
                    ElseIf a = vbNo Then
                        cmdnew.Caption = "New Book Out"
                        cmdnew.Enabled = True
                        cmdedit.Caption = "Add Book Out Data"
                        cmddelete.Enabled = True
                        cmddelete.Caption = "Delete Book Out"
                        cmddeletepart.Caption = "Delete Book Out Parts"
                        cmddeletepart.Enabled = True
                        txtnobookout.Enabled = True
                        txtnobookout.Text = ""
                        txtnobookout.SetFocus
                        txtbookout.Enabled = False
                        txtcust.Enabled = False
                        txtpo.Enabled = False
                        txtremark.Enabled = False
                        If Not dgdeletebookoutparts.Col = 0 Then
                            adotempdelete.Recordset.AddNew
                            dgdeletebookoutparts.Col = 0
                            adotempdelete.Refresh
                        End If
                        dgtempbookout.Visible = False
                        dgbookout.Visible = True
                        dgdeletebookoutparts.Visible = False
                        adoproc.RecordSource = "call proc_delete_temp_delete_book_out()"
                        adoproc.Refresh
                        adotempdelete.Refresh
                        adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = '" & txtnobookout.Text & "'"
                        adobookout.Refresh
                End If
                Else: MsgBox "Delete allowed for same period only!", vbOKOnly, "Error"
                adotempdelete.Recordset.AddNew
                adotempdelete.Refresh
                cmdedit_Click
                End If
    End If
    End If
End Sub

Private Sub dgtempbookout_AfterColEdit(ByVal ColIndex As Integer)
    If dgtempbookout.Col = 0 Then
        If dgtempbookout.Columns(0).Value < 1 Then
            MsgBox "Qty Should Be More than 0", vbOKOnly, "Error"
            Else
                qty = dgtempbookout.Columns(0).Value
                dgtempbookout.Col = 1
        End If
        ElseIf dgtempbookout.Col = 1 Then
            adoproc.RecordSource = "select func_res_pn('" & dgtempbookout.Columns(1) & "'), func_description('" & dgtempbookout.Columns(1) & "'), func_type('" & dgtempbookout.Columns(1) & "'), func_manufacturer('" & dgtempbookout.Columns(1) & "'), func_stock('" & dgtempbookout.Columns(1) & "'), func_search_update_book_out('" & dgtempbookout.Columns(1) & "', '" & txtnobookout.Text & "')"
            adoproc.Refresh
            dgtempbookout.Columns(2) = adoproc.Recordset.Fields(0).Value
            dgtempbookout.Columns(3) = adoproc.Recordset.Fields(1).Value
            dgtempbookout.Columns(4) = adoproc.Recordset.Fields(2).Value
            dgtempbookout.Columns(5) = adoproc.Recordset.Fields(3).Value
            stock = adoproc.Recordset.Fields(4).Value
            If Not dgtempbookout.Columns(2) = "Parts Unknown" Then
                If adoproc.Recordset.Fields(5).Value = 1 Then
                    MsgBox " Cannot add double part number!", vbOKOnly, "Error"
                    dgtempbookout.Columns(1).Value = ""
                    dgtempbookout.Columns(2) = ""
                    dgtempbookout.Columns(3) = ""
                    dgtempbookout.Columns(4) = ""
                    dgtempbookout.Columns(5) = ""
                    dgtempbookout.Columns(0) = "0"
                    dgtempbookout.Col = 0
                    ElseIf stock < qty Then
                MsgBox "Stock Not Available For Book Out Transaction", vbOKOnly, "Error"
                dgtempbookout.Columns(1).Value = ""
                dgtempbookout.Columns(2) = ""
                dgtempbookout.Columns(3) = ""
                dgtempbookout.Columns(4) = ""
                dgtempbookout.Columns(5) = ""
                dgtempbookout.Columns(0) = "0"
                dgtempbookout.Col = 0
                Else
                dgtempbookout.Col = 3
                dgtempbookout.Col = 4
                dgtempbookout.Col = 5
            End If
            End If
    End If
End Sub

Private Sub dgtempbookout_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgtempbookout.Col = 5 Then
            adoproc.RecordSource = "select * from temp_book_out where Part_Number = '" & dgtempbookout.Columns(1).Value & "'"
            adoproc.Refresh
            If Not adoproc.Recordset.EOF Then
                MsgBox "Not allowed to input double part number, please check", vbOKOnly, "Error"
                dgtempbookout.Columns(1).Value = ""
                dgtempbookout.Columns(2) = ""
                dgtempbookout.Columns(3) = ""
                dgtempbookout.Columns(4) = ""
                dgtempbookout.Columns(5) = ""
                dgtempbookout.Columns(0) = "0"
                dgtempbookout.Col = 0
            Else
            adotemp.Recordset.AddNew
            dgtempbookout.Col = 0
            End If
    End If
    End If
End Sub

Private Sub dtfrom_Change()
    adosearch.RecordSource = "select no_book_out as 'No Book Out', book_out as 'Book Out', date_book_out as 'Date Book Out', qty_book_out as 'Qty Book Out', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark', contract_type as 'Contract Type', del_note_type as 'Delivery Type' from d_book_out inner join book_out using(no_book_out) inner join parts using(part_no) inner join customer_contract using (no_po) where no_book_out like '" & txtsearchnomor.Text & "' and book_out like '" & txtsearchbookout.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_book_out between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub dtto_Change()
    adosearch.RecordSource = "select no_book_out as 'No Book Out', book_out as 'Book Out', date_book_out as 'Date Book Out', qty_book_out as 'Qty Book Out', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark', contract_type as 'Contract Type', del_note_type as 'Delivery Type' from d_book_out inner join book_out using(no_book_out) inner join parts using(part_no) inner join customer_contract using (no_po) where no_book_out like '" & txtsearchnomor.Text & "' and book_out like '" & txtsearchbookout.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_book_out between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
    
    txtkode.Text = Format$(Date, "YYYYMMDD")
    txtdate.Text = Date
    txtdatebookout.Text = Format$(Date, "DD-MM-YYYY")
    
    adosearch.ConnectionString = s
    adosearch.CommandType = adCmdText
    
    adoproc.ConnectionString = s
    adoproc.CommandType = adCmdText
    
    adono.ConnectionString = s
    adono.CommandType = adCmdText
    
    adocontract.ConnectionString = s
    adocontract.CommandType = adCmdText
    
    adotemp.ConnectionString = s
    adotemp.CommandType = adCmdText
    adotemp.RecordSource = "select * from temp_book_out"
    adotemp.Refresh
    
    adotempdelete.ConnectionString = s
    adotempdelete.CommandType = adCmdText
    adotempdelete.RecordSource = "select * from temp_delete_book_out"
    adotempdelete.Refresh
    
    adobookout.ConnectionString = s
    adobookout.CommandType = adCmdText
    adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = '" & txtnobookout.Text & "'"
    adobookout.Refresh
    
    adouser.ConnectionString = s
    adouser.CommandType = adCmdText
    adouser.RecordSource = "select initial from user where user_name = '" & Mid(frmmainmenu.Caption, 41, 5) & "'"
    adouser.Refresh
    txtuser.Text = adouser.Recordset.Fields(0).Value
    
    dtfrom.Value = Date
    dtto.Value = Date
    txtsearchnomor.Text = "%"
    txtsearchbookout.Text = "%"
    txtsearchpo.Text = "%"
    txtsearchcustomer.Text = "%"
    txtsearchparts.Text = "%"
    txtsearchremark.Text = "%"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    adoproc.RecordSource = "call proc_delete_temp_book_out()"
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


Private Sub txtbookout_GotFocus()
    txtbookout.BackColor = &HC0FFFF
End Sub

Private Sub txtbookout_LostFocus()
    txtbookout.BackColor = &HFFFFFF
End Sub

Private Sub txtcust_GotFocus()
    txtcust.BackColor = &HC0FFFF
End Sub

Private Sub txtcust_LostFocus()
    txtcust.BackColor = &HFFFFFF
End Sub

Private Sub txtnobookout_Change()
    adoproc.RecordSource = "select * from book_out where no_book_out = '" & txtnobookout.Text & "'"
    adoproc.Refresh
    If Not adoproc.Recordset.EOF Then
        txtbookout.Text = adoproc.Recordset.Fields(1).Value
        txtdatebookout.Text = Format$(adoproc.Recordset.Fields(2).Value, "DD-MM-YYYY")
        txtcust.Text = adoproc.Recordset.Fields(4).Value
        txtpo.Text = adoproc.Recordset.Fields(5).Value
        cmbdel.Text = adoproc.Recordset.Fields(6).Value
        txtremark.Text = adoproc.Recordset.Fields(7).Value
        txtini.Text = adoproc.Recordset.Fields(8).Value
        'dgbookout.Visible = True
        'dgtempbookout.Visible = False
        adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = '" & txtnobookout.Text & "'"
        adobookout.Refresh
        Else
            txtbookout.Text = ""
            txtdatebookout.Text = ""
            txtcust.Text = ""
            txtpo.Text = ""
            txtremark.Text = ""
            txtini.Text = ""
            adobookout.RecordSource = "select qty_book_out as 'Qty_Book_Out', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_out inner join parts using(part_no) where no_book_out = ''"
            adobookout.Refresh
    End If
    
End Sub

Private Sub txtnobookout_GotFocus()
    txtnobookout.BackColor = &HC0FFFF
End Sub

Private Sub txtnobookout_LostFocus()
    txtnobookout.BackColor = &HFFFFFF
End Sub

Private Sub txtpo_Change()
    adocontract.RecordSource = "select * from customer_contract where no_po = '" & txtpo.Text & "'"
    adocontract.Refresh
    If Not adocontract.Recordset.EOF Then
        'green
        shape.BackColor = &HC000&
        cmbtype.Text = adocontract.Recordset.Fields(2).Value
        cmbtype.Enabled = False
        Else
            'red
            shape.BackColor = &HFF&
            cmbtype.Enabled = True
            End If
    If txtpo.Text = "" Then
        cmbtype.Enabled = False
    End If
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

Private Sub txtsearchbookout_Change()
    adosearch.RecordSource = "select no_book_out as 'No Book Out', book_out as 'Book Out', date_book_out as 'Date Book Out', qty_book_out as 'Qty Book Out', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark', contract_type as 'Contract Type', del_note_type as 'Delivery Type' from d_book_out inner join book_out using(no_book_out) inner join parts using(part_no) inner join customer_contract using (no_po) where no_book_out like '" & txtsearchnomor.Text & "' and book_out like '" & txtsearchbookout.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_book_out between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchbookout_GotFocus()
    txtsearchbookout.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchbookout_LostFocus()
    txtsearchbookout.BackColor = &HFFFFFF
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

Private Sub txtsearchnomor_Change()
    adosearch.RecordSource = "select no_book_out as 'No Book Out', book_out as 'Book Out', date_book_out as 'Date Book Out', qty_book_out as 'Qty Book Out', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark', contract_type as 'Contract Type', del_note_type as 'Delivery Type' from d_book_out inner join book_out using(no_book_out) inner join parts using(part_no) inner join customer_contract using (no_po) where no_book_out like '" & txtsearchnomor.Text & "' and book_out like '" & txtsearchbookout.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_book_out between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchparts_Change()
    adosearch.RecordSource = "select no_book_out as 'No Book Out', book_out as 'Book Out', date_book_out as 'Date Book Out', qty_book_out as 'Qty Book Out', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark', contract_type as 'Contract Type', del_note_type as 'Delivery Type' from d_book_out inner join book_out using(no_book_out) inner join parts using(part_no) inner join customer_contract using (no_po) where no_book_out like '" & txtsearchnomor.Text & "' and book_out like '" & txtsearchbookout.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_book_out between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchpo_Change()
    adosearch.RecordSource = "select no_book_out as 'No Book Out', book_out as 'Book Out', date_book_out as 'Date Book Out', qty_book_out as 'Qty Book Out', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark', contract_type as 'Contract Type', del_note_type as 'Delivery Type' from d_book_out inner join book_out using(no_book_out) inner join parts using(part_no) inner join customer_contract using (no_po) where no_book_out like '" & txtsearchnomor.Text & "' and book_out like '" & txtsearchbookout.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_book_out between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchremark_Change()
    adosearch.RecordSource = "select no_book_out as 'No Book Out', book_out as 'Book Out', date_book_out as 'Date Book Out', qty_book_out as 'Qty Book Out', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark', contract_type as 'Contract Type', del_note_type as 'Delivery Type' from d_book_out inner join book_out using(no_book_out) inner join parts using(part_no) inner join customer_contract using (no_po) where no_book_out like '" & txtsearchnomor.Text & "' and book_out like '" & txtsearchbookout.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_book_out between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchcustomer_Change()
    adosearch.RecordSource = "select no_book_out as 'No Book Out', book_out as 'Book Out', date_book_out as 'Date Book Out', qty_book_out as 'Qty Book Out', part_no as 'Part Number', description as 'Description', no_po as 'No Contract', customer as 'Customer', remark as 'Remark', contract_type as 'Contract Type', del_note_type as 'Delivery Type' from d_book_out inner join book_out using(no_book_out) inner join parts using(part_no) inner join customer_contract using (no_po) where no_book_out like '" & txtsearchnomor.Text & "' and book_out like '" & txtsearchbookout.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and customer like '" & txtsearchcustomer.Text & "' and date_book_out between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

