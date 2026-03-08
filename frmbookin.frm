VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmbookin 
   BackColor       =   &H00FFFFFF&
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - BOOK IN"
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
      TabIndex        =   43
      Top             =   960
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
      TabIndex        =   40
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
      TabIndex        =   39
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
      TabIndex        =   38
      Top             =   600
      Visible         =   0   'False
      Width           =   1575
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
      TabIndex        =   37
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   12975
      Left            =   240
      TabIndex        =   23
      Top             =   960
      Width           =   18615
      _ExtentX        =   32835
      _ExtentY        =   22886
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   617
      WordWrap        =   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Book In"
      TabPicture(0)   =   "frmbookin.frx":0000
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
      Tab(0).Control(14)=   "dgdeletebookinparts"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "dgtempbookin"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "adoproc"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "dgbookin"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "cmddelete"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "cmdedit"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "cmdnew"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "txtnobookin"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "txtbookin"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "txtpo"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "txtremark"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "txtini"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "txtsupp"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "txtdatebookin"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "adobookin"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "adotemp"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "cmddeletepart"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "adotempdelete"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).ControlCount=   32
      TabCaption(1)   =   "Search Book In"
      TabPicture(1)   =   "frmbookin.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "txtsearchbookin"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "dtfrom"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "adosearch"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "txtsearchparts"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "txtsearchremark"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "txtsearchpo"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "txtsearchsupplier"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "txtsearchnomor"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "dgsearch"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "dtto"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "Label25"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "Label24"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "Label23"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "Label22"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "Label21"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "Label20"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "Label19"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).Control(17)=   "Label18"
      Tab(1).Control(17).Enabled=   0   'False
      Tab(1).Control(18)=   "Label17"
      Tab(1).Control(18).Enabled=   0   'False
      Tab(1).Control(19)=   "Label11"
      Tab(1).Control(19).Enabled=   0   'False
      Tab(1).ControlCount=   20
      Begin VB.TextBox txtsearchbookin 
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
      Begin MSComCtl2.DTPicker dtfrom 
         Height          =   405
         Left            =   -67560
         TabIndex        =   19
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
      Begin MSAdodcLib.Adodc adotempdelete 
         Height          =   330
         Left            =   240
         Top             =   6720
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
      Begin VB.CommandButton cmddeletepart 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Delete Book In Parts"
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
         TabIndex        =   13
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
      Begin MSAdodcLib.Adodc adobookin 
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
      Begin VB.TextBox txtdatebookin 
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
      Begin MSAdodcLib.Adodc adosearch 
         Height          =   330
         Left            =   -74760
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
         TabIndex        =   17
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
         TabIndex        =   18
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
         TabIndex        =   15
         Top             =   1560
         Width           =   1935
      End
      Begin VB.TextBox txtsearchsupplier 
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
         TabIndex        =   16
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
         TabIndex        =   14
         Top             =   600
         Width           =   1935
      End
      Begin MSDataGridLib.DataGrid dgsearch 
         Bindings        =   "frmbookin.frx":0038
         Height          =   9135
         Left            =   -74760
         TabIndex        =   21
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
      Begin VB.TextBox txtsupp 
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
         TabIndex        =   3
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
         TabIndex        =   6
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
         TabIndex        =   5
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
         TabIndex        =   4
         Top             =   2160
         Width           =   1935
      End
      Begin VB.TextBox txtbookin 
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
      Begin VB.TextBox txtnobookin 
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
      Begin VB.CommandButton cmdnew 
         BackColor       =   &H00FFFFFF&
         Caption         =   "New Book In"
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
         TabIndex        =   10
         Top             =   11880
         Width           =   4200
      End
      Begin VB.CommandButton cmdedit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Add Book In Data"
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
         TabIndex        =   11
         Top             =   11880
         Width           =   4200
      End
      Begin VB.CommandButton cmddelete 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Delete Book In"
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
         TabIndex        =   12
         Top             =   11880
         Width           =   4200
      End
      Begin MSDataGridLib.DataGrid dgbookin 
         Bindings        =   "frmbookin.frx":0050
         Height          =   8415
         Left            =   240
         TabIndex        =   8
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
      Begin MSDataGridLib.DataGrid dgtempbookin 
         Bindings        =   "frmbookin.frx":0068
         Height          =   8415
         Left            =   240
         TabIndex        =   7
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
      Begin MSDataGridLib.DataGrid dgdeletebookinparts 
         Bindings        =   "frmbookin.frx":007E
         Height          =   8415
         Left            =   240
         TabIndex        =   9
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
      Begin MSComCtl2.DTPicker dtto 
         Height          =   405
         Left            =   -64560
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
         Format          =   16580609
         CurrentDate     =   41198
         MinDate         =   32874
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Book In :"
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
         TabIndex        =   53
         Top             =   1125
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
         Caption         =   "Book In Remark :"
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
         TabIndex        =   48
         Top             =   3060
         Width           =   2175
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
         Caption         =   "Supplier :"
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
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "No. Purchase Order :"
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
      Begin VB.Label Label17 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "No. Book In :"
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
         TabIndex        =   44
         Top             =   645
         Width           =   1935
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
         TabIndex        =   42
         Top             =   765
         Width           =   135
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Date Book In"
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
         TabIndex        =   41
         Top             =   765
         Width           =   2295
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Search Book In"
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
         TabIndex        =   36
         Top             =   645
         Width           =   1935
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
         TabIndex        =   35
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
         TabIndex        =   34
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
         TabIndex        =   33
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
         TabIndex        =   32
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
         TabIndex        =   31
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
         TabIndex        =   30
         Top             =   2205
         Width           =   135
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Supplier"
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
         TabIndex        =   29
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
         TabIndex        =   28
         Top             =   1725
         Width           =   135
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Book In"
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
         TabIndex        =   27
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
         TabIndex        =   26
         Top             =   1245
         Width           =   135
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "No Book In"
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
         TabIndex        =   25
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
         TabIndex        =   24
         Top             =   765
         Width           =   135
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "B O O K   I N"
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
      TabIndex        =   22
      Top             =   0
      Width           =   18495
   End
   Begin VB.Line Line1 
      BorderWidth     =   5
      X1              =   240
      X2              =   18840
      Y1              =   840
      Y2              =   840
   End
End
Attribute VB_Name = "frmbookin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmddelete_Click()
    If cmddelete.Caption = "Delete Book In" Then
        cmdnew.Enabled = False
        txtnobookin.Text = ""
        txtnobookin.SetFocus
        cmdedit.Enabled = True
        cmdedit.Caption = "Cancel"
        cmddelete.Caption = "Delete"
        cmddeletepart.Enabled = False
        dgtempbookin.Visible = False
        dgbookin.Visible = True
        dgdeletebookinparts.Visible = False
        ElseIf cmddelete.Caption = "Delete" Then
            MsgBox "Please make sure there is no minus qty in your stock after delete!", vbOKOnly, "Attention"
            cmdnew.Enabled = True
            cmdedit.Caption = "Add Book In Data"
            cmddelete.Caption = "Delete Book In"
            cmddeletepart.Enabled = True
            dgtempbookin.Visible = False
            dgbookin.Visible = True
            dgdeletebookinparts.Visible = False
            adoproc.RecordSource = "select * from book_in where no_book_in = '" & txtnobookin.Text & "'"
            adoproc.Refresh
            If Not adoproc.Recordset.EOF Then
                adoproc.RecordSource = "call proc_delete_book_in('" & txtnobookin.Text & "')"
                adoproc.Refresh
                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Message"
                Else
                    MsgBox "Book In Data Does Not Exist!", vbOKOnly, "Error"
            End If
            txtnobookin.Text = ""
            txtnobookin.SetFocus
    End If
End Sub

Private Sub cmddeletepart_Click()
        cmddeletepart.Enabled = False
        cmddelete.Enabled = False
        cmdedit.Caption = "Cancel"
        cmdnew.Enabled = False
        txtnobookin.Enabled = True
        txtnobookin.Text = ""
        txtnobookin.SetFocus
        txtbookin.Enabled = False
        txtsupp.Enabled = False
        txtpo.Enabled = False
        txtremark.Enabled = False
        dgtempbookin.Visible = False
        dgbookin.Visible = False
        dgdeletebookinparts.Visible = True
        adotempdelete.Refresh
        adotempdelete.Recordset.AddNew
End Sub

Private Sub cmdedit_Click()
    If cmdedit.Caption = "Cancel" Then
        cmdnew.Caption = "New Book In"
        cmdnew.Enabled = True
        cmdedit.Caption = "Add Book In Data"
        cmddelete.Enabled = True
        cmddelete.Caption = "Delete Book In"
        cmddeletepart.Enabled = True
        txtnobookin.Enabled = True
        txtnobookin.Text = ""
        txtnobookin.SetFocus
        txtbookin.Enabled = False
        txtsupp.Enabled = False
        txtpo.Enabled = False
        txtremark.Enabled = False
        dgtempbookin.Visible = False
        dgbookin.Visible = True
        dgdeletebookinparts.Visible = False
        adoproc.RecordSource = "call proc_delete_temp_book_in()"
        adoproc.Refresh
        adoproc.RecordSource = "call proc_delete_temp_delete_book_in()"
        adoproc.Refresh
        adotemp.Refresh
        adotempdelete.Refresh
        adobookin.RecordSource = "select qty_book_in as 'Qty_Book_In', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_in inner join parts using(part_no) where no_book_in = '" & txtnobookin.Text & "'"
        adobookin.Refresh
        ElseIf cmdedit.Caption = "Add Book In Data" Then
            cmdnew.Caption = "Update"
            cmdnew.Enabled = True
            cmdedit.Caption = "Cancel"
            cmdedit.Enabled = True
            cmddelete.Enabled = False
            cmddeletepart.Enabled = False
            txtnobookin.Text = ""
            txtnobookin.SetFocus
            txtbookin.Enabled = True
            txtsupp.Enabled = True
            txtpo.Enabled = True
            txtremark.Enabled = True
            dgtempbookin.Visible = True
            dgbookin.Visible = False
            dgdeletebookinparts.Visible = False
            adoproc.RecordSource = "call proc_delete_temp_book_in()"
            adoproc.Refresh
            adotemp.Refresh
            adotemp.RecordSource = "select * from temp_book_in"
            adotemp.Refresh
            adotemp.Recordset.AddNew
    End If
End Sub

Private Sub cmdnew_Click()
    If cmdnew.Caption = "New Book In" Then
        cmdnew.Caption = "Save"
        txtnobookin.Text = ""
        txtnobookin.SetFocus
        txtbookin.Enabled = True
        txtsupp.Enabled = True
        txtpo.Enabled = True
        txtremark.Enabled = True
        cmdedit.Enabled = True
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        cmddeletepart.Enabled = False
        dgtempbookin.Visible = True
        dgbookin.Visible = False
        dgdeletebookinparts.Visible = False
        adono.RecordSource = "call proc_new_no_book_in('" & txtkode.Text & "')"
        adono.Refresh
        txtnomor.Text = adono.Recordset.Fields(0).Value
        txtnobookin.Text = adono.Recordset.Fields(0).Value
        txtnobookin.Enabled = False
        txtdatebookin.Text = Format$(Date, "DD-MM-YYYY")
        txtini.Text = txtuser.Text
        adoproc.RecordSource = "call proc_delete_temp_book_in()"
        adoproc.Refresh
        adotemp.Refresh
        adotemp.RecordSource = "select * from temp_book_in"
        adotemp.Refresh
        adotemp.Recordset.AddNew
        ElseIf cmdnew.Caption = "Save" Then
            If txtsupp.Text = "" Then
                MsgBox "Supplier Cannot be Empty!", vbOKOnly, "Error"
                txtsupp.SetFocus
                Else
                    If Not dgtempbookin.Col = 0 Then
                        adotemp.Recordset.AddNew
                        dgtempbookin.Col = 0
                        adotemp.Refresh
                    End If
                        adoproc.RecordSource = "Call proc_insert_book_in('" & txtnobookin.Text & "', '" & txtbookin.Text & "', '" & txtsupp.Text & "', '" & txtpo.Text & "', '" & txtremark.Text & "', '" & txtuser.Text & "')"
                        adoproc.Refresh
                        txtupdate.Text = txtnobookin.Text
                        a = MsgBox("Do You Want To Print Book In Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                            If a = vbYes Then
                                'print
                                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert Book In Data"
                                ElseIf a = vbNo Then
                                    MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert Book In Data"
                            End If
                        cmdnew.Caption = "New Book In"
                        cmdedit.Enabled = True
                        cmdedit.Caption = "Add Book In Data"
                        cmddelete.Enabled = True
                        cmddeletepart.Enabled = True
                        txtnobookin.Enabled = True
                        txtnobookin.Text = ""
                        txtnobookin.Text = txtupdate.Text
                        txtbookin.Enabled = False
                        txtsupp.Enabled = False
                        txtpo.Enabled = False
                        txtremark.Enabled = False
                        dgtempbookin.Visible = False
                        dgbookin.Visible = True
                        dgdeletebookinparts.Visible = False
                    adobookin.RecordSource = "select qty_book_in as 'Qty_Book_In', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_in inner join parts using(part_no) where no_book_in = '" & txtupdate.Text & "'"
                    adobookin.Refresh
            End If
            ElseIf cmdnew.Caption = "Update" Then
                If txtnobookin.Text = "" Then
                MsgBox "Please fill in Book In Number to update!", vbOKOnly, "Error"
                txtnobookin.SetFocus
                Else
                    If Mid(txtkode.Text, 5, 2) = Mid(txtnobookin.Text, 6, 2) Then
                        If Not dgtempbookin.Col = 0 Then
                            adotemp.Recordset.AddNew
                            dgtempbookin.Col = 0
                            adotemp.Refresh
                        End If
                            adoproc.RecordSource = "Call proc_update_book_in('" & txtnobookin.Text & "', '" & txtbookin.Text & "', '" & txtsupp.Text & "', '" & txtpo.Text & "', '" & txtremark.Text & "')"
                            adoproc.Refresh
                        If adoproc.Recordset.Fields(0).Value = "Book In Data Already Updated!" Then
                            txtupdate.Text = txtnobookin.Text
                            a = MsgBox("Book In Data Updated! Do You Want To Reprint Updated Book In Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                            If a = vbYes Then
                                'print
                                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Add Book In Data"
                                Else
                                    MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Add Book In Data"
                            End If
                            cmdnew.Caption = "New Book In"
                            cmdedit.Enabled = True
                            cmdedit.Caption = "Add Book In Data"
                            cmddelete.Enabled = True
                            cmddeletepart.Enabled = True
                            txtnobookin.Enabled = True
                            txtnobookin.Text = txtupdate.Text
                            txtbookin.Enabled = False
                            txtsupp.Enabled = False
                            txtpo.Enabled = False
                            txtremark.Enabled = False
                            dgtempbookin.Visible = False
                            dgbookin.Visible = True
                            dgdeletebookinparts.Visible = False
                            adobookin.RecordSource = "select qty_book_in as 'Qty_Book_In', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_in inner join parts using(part_no) where no_book_in = '" & txtupdate.Text & "'"
                            adobookin.Refresh
                        Else: MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Error"
                        cmdedit_Click
                        End If
            Else: MsgBox "Update allowed for same period only!", vbOKOnly, "Error"
        cmdedit_Click
            End If
        End If
    End If
End Sub


Private Sub dgdeletebookinparts_AfterColEdit(ByVal ColIndex As Integer)
    If dgdeletebookinparts.Col = 0 Then
        adoproc.RecordSource = "select func_qty_book_in('" & txtnobookin.Text & "', '" & dgdeletebookinparts.Columns(0) & "'), func_res_pn('" & dgdeletebookinparts.Columns(0).Value & "'), func_description('" & dgdeletebookinparts.Columns(0) & "'), func_type('" & dgdeletebookinparts.Columns(0) & "'), func_manufacturer('" & dgdeletebookinparts.Columns(0) & "')"
        adoproc.Refresh
        If adoproc.Recordset.Fields(0).Value > 0 Then
            dgdeletebookinparts.Columns(1) = adoproc.Recordset.Fields(0).Value
            dgdeletebookinparts.Columns(2) = adoproc.Recordset.Fields(1).Value
            dgdeletebookinparts.Columns(3) = adoproc.Recordset.Fields(2).Value
            dgdeletebookinparts.Columns(4) = adoproc.Recordset.Fields(3).Value
            dgdeletebookinparts.Columns(5) = adoproc.Recordset.Fields(4).Value
            If Not dgdeletebookinparts.Columns(2) = "Parts Unknown" Then
                dgdeletebookinparts.Col = 3
                dgdeletebookinparts.Col = 4
                dgdeletebookinparts.Col = 5
            End If
            Else
                MsgBox "Part doesn't exist in book in data! Please check Part Number and No Book In.", vbOKOnly, "Error"
                dgdeletebookinparts.Columns(1) = ""
                dgdeletebookinparts.Columns(2) = ""
                dgdeletebookinparts.Columns(3) = ""
                dgdeletebookinparts.Columns(4) = ""
                dgdeletebookinparts.Columns(5) = ""
                dgdeletebookinparts.Columns(0) = "0"
                dgdeletebookinparts.Col = 0
        End If
    End If
End Sub

Private Sub dgdeletebookinparts_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgdeletebookinparts.Col = 5 Then
            If Mid(txtkode.Text, 5, 2) = Mid(txtnobookin.Text, 6, 2) Then
            a = MsgBox("Are You Sure Want To Delete This Part From Book In Transaction?", vbYesNo, "Delete Book In Parts")
                If a = vbYes Then
                    If txtnobookin.Text = "" Then
                        MsgBox "No Book In cannot be empty!", vbOKOnly, "Error"
                        txtnobookin.Text = ""
                        txtnobookin.SetFocus
                        Else
                    adoproc.RecordSource = "call proc_delete_book_in_part('" & txtnobookin.Text & "', '" & dgdeletebookinparts.Columns(0).Value & "')"
                    adoproc.Refresh
                    adotempdelete.Refresh
                    txtupdate.Text = txtnobookin.Text
                    cmdnew.Caption = "New Book In"
                    cmdnew.Enabled = True
                    cmdedit.Caption = "Add Book In Data"
                    cmddelete.Enabled = True
                    cmddelete.Caption = "Delete Book In"
                    cmddeletepart.Caption = "Delete Book In Parts"
                    cmddeletepart.Enabled = True
                    txtnobookin.Enabled = True
                    txtnobookin.Text = txtupdate.Text
                    txtbookin.Enabled = False
                    txtsupp.Enabled = False
                    txtpo.Enabled = False
                    txtremark.Enabled = False
                    If Not dgdeletebookinparts.Col = 0 Then
                        adotempdelete.Recordset.AddNew
                        dgdeletebookinparts.Col = 0
                        adotempdelete.Refresh
                    End If
                    dgtempbookin.Visible = False
                    dgbookin.Visible = True
                    dgdeletebookinparts.Visible = False
                    adoproc.RecordSource = "call proc_delete_temp_delete_book_in()"
                    adoproc.Refresh
                    adotempdelete.Refresh
                    adobookin.RecordSource = "select qty_book_in as 'Qty_Book_In', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_in inner join parts using(part_no) where no_book_in = '" & txtupdate.Text & "'"
                    adobookin.Refresh
                    a = MsgBox("Selected Book In Data Has Been Deleted! Do You Want To Reprint Updated Book In Data?", vbYesNo, adoproc.Recordset.Fields(0).Value)
                    If a = vbYes Then
                        'print
                    End If
                    End If
                    ElseIf a = vbNo Then
                        cmdnew.Caption = "New Book In"
                        cmdnew.Enabled = True
                        cmdedit.Caption = "Add Book In Data"
                        cmddelete.Enabled = True
                        cmddelete.Caption = "Delete Book In"
                        cmddeletepart.Caption = "Delete Book In Parts"
                        cmddeletepart.Enabled = True
                        txtnobookin.Enabled = True
                        txtnobookin.Text = ""
                        txtnobookin.SetFocus
                        txtbookin.Enabled = False
                        txtsupp.Enabled = False
                        txtpo.Enabled = False
                        txtremark.Enabled = False
                        dgtempbookin.Visible = False
                        dgbookin.Visible = True
                        dgdeletebookinparts.Visible = False
                        If Not dgdeletebookinparts.Col = 0 Then
                            adotempdelete.Recordset.AddNew
                            dgdeletebookinparts.Col = 0
                            adotempdelete.Refresh
                        End If
                        adoproc.RecordSource = "call proc_delete_temp_delete_book_in()"
                        adoproc.Refresh
                        adotempdelete.Refresh
                        adobookin.RecordSource = "select qty_book_in as 'Qty_Book_In', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_in inner join parts using(part_no) where no_book_in = '" & txtnobookin.Text & "'"
                        adobookin.Refresh
                End If
                Else: MsgBox "Delete allowed for same period only!", vbOKOnly, "Error"
                adotempdelete.Recordset.AddNew
                adotempdelete.Refresh
                cmdedit_Click
                End If
    End If
    End If
End Sub

Private Sub dgtempbookin_AfterColEdit(ByVal ColIndex As Integer)
    If dgtempbookin.Col = 0 Then
        If dgtempbookin.Columns(0).Value < 1 Then
            MsgBox "Qty Should Be More than 0", vbOKOnly, "Error"
            Else
                dgtempbookin.Col = 1
        End If
                ElseIf dgtempbookin.Col = 1 Then
                adoproc.RecordSource = "select func_res_pn('" & dgtempbookin.Columns(1) & "'), func_description('" & dgtempbookin.Columns(1) & "'), func_type('" & dgtempbookin.Columns(1) & "'), func_manufacturer('" & dgtempbookin.Columns(1) & "'), func_search_update_book_in('" & dgtempbookin.Columns(1) & "', '" & txtnobookin.Text & "')"
                adoproc.Refresh
                dgtempbookin.Columns(2) = adoproc.Recordset.Fields(0).Value
                dgtempbookin.Columns(3) = adoproc.Recordset.Fields(1).Value
                dgtempbookin.Columns(4) = adoproc.Recordset.Fields(2).Value
                dgtempbookin.Columns(5) = adoproc.Recordset.Fields(3).Value
                If Not dgtempbookin.Columns(2) = "Parts Unknown" Then
                    If adoproc.Recordset.Fields(4).Value = 1 Then
                        MsgBox "Cannot add double part number!", vbOKOnly, "Error"
                        dgtempbookin.Columns(1).Value = ""
                        dgtempbookin.Columns(2) = ""
                        dgtempbookin.Columns(3) = ""
                        dgtempbookin.Columns(4) = ""
                        dgtempbookin.Columns(5) = ""
                        dgtempbookin.Columns(0) = "0"
                        dgtempbookin.Col = 0
                    Else
                    dgtempbookin.Col = 3
                    dgtempbookin.Col = 4
                    dgtempbookin.Col = 5
                End If
                End If
    End If
End Sub
Private Sub dgtempbookin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgtempbookin.Col = 5 Then
            adoproc.RecordSource = "select * from temp_book_in where Part_Number = '" & dgtempbookin.Columns(1).Value & "'"
            adoproc.Refresh
            If Not adoproc.Recordset.EOF Then
                MsgBox "Not allowed to input double part number, please check", vbOKOnly, "Error"
                dgtempbookin.Columns(1).Value = ""
                dgtempbookin.Columns(2) = ""
                dgtempbookin.Columns(3) = ""
                dgtempbookin.Columns(4) = ""
                dgtempbookin.Columns(5) = ""
                dgtempbookin.Columns(0) = "0"
                dgtempbookin.Col = 0
            Else
        adotemp.Recordset.AddNew
        dgtempbookin.Col = 0
        End If
    End If
    End If
End Sub

Private Sub dtfrom_Change()
    adosearch.RecordSource = "select no_book_in as 'No Book In', book_in as 'Book In', date_book_in as 'Date Book In', qty_book_in as 'Qty Book In', part_no as 'Part Number', description as 'Description', no_po as 'No PO', supplier as 'Supplier', remark as 'Remark' from d_book_in inner join book_in using(no_book_in) inner join parts using(part_no) where no_book_in like '" & txtsearchnomor.Text & "' and book_in like '" & txtsearchbookin.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and supplier like '" & txtsearchsupplier.Text & "' and date_book_in between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub dtto_Change()
    adosearch.RecordSource = "select no_book_in as 'No Book In', book_in as 'Book In', date_book_in as 'Date Book In', qty_book_in as 'Qty Book In', part_no as 'Part Number', description as 'Description', no_po as 'No PO', supplier as 'Supplier', remark as 'Remark' from d_book_in inner join book_in using(no_book_in) inner join parts using(part_no) where no_book_in like '" & txtsearchnomor.Text & "' and book_in like '" & txtsearchbookin.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and supplier like '" & txtsearchsupplier.Text & "' and date_book_in between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
    
    txtkode.Text = Format$(Date, "YYYYMMDD")
    txtdate.Text = Date
    txtdatebookin.Text = Format$(Date, "DD-MM-YYYY")
    
    adosearch.ConnectionString = s
    adosearch.CommandType = adCmdText
    
    adoproc.ConnectionString = s
    adoproc.CommandType = adCmdText
    
    adono.ConnectionString = s
    adono.CommandType = adCmdText
    
    adotemp.ConnectionString = s
    adotemp.CommandType = adCmdText
    adotemp.RecordSource = "select * from temp_book_in"
    adotemp.Refresh
    
    adotempdelete.ConnectionString = s
    adotempdelete.CommandType = adCmdText
    adotempdelete.RecordSource = "select * from temp_delete_book_in"
    adotempdelete.Refresh
    
    adobookin.ConnectionString = s
    adobookin.CommandType = adCmdText
    adobookin.RecordSource = "select qty_book_in as 'Qty_Book_In', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_in inner join parts using(part_no) where no_book_in = '" & txtnobookin.Text & "'"
    adobookin.Refresh
    
    adouser.ConnectionString = s
    adouser.CommandType = adCmdText
    adouser.RecordSource = "select initial from user where user_name = '" & Mid(frmmainmenu.Caption, 41, 5) & "'"
    adouser.Refresh
    txtuser.Text = adouser.Recordset.Fields(0).Value
    
    dtfrom.Value = Date
    dtto.Value = Date
    txtsearchnomor.Text = "%"
    txtsearchbookin.Text = "%"
    txtsearchpo.Text = "%"
    txtsearchsupplier.Text = "%"
    txtsearchparts.Text = "%"
    txtsearchremark.Text = "%"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    adoproc.RecordSource = "call proc_delete_temp_book_in()"
    adoproc.Refresh
    adotemp.Refresh
End Sub



Private Sub txtbookin_GotFocus()
    txtbookin.BackColor = &HC0FFFF
End Sub

Private Sub txtbookin_LostFocus()
    txtbookin.BackColor = &HFFFFFF
End Sub

Private Sub txtnobookin_Change()
    adoproc.RecordSource = "select * from book_in where no_book_in = '" & txtnobookin.Text & "'"
    adoproc.Refresh
    If Not adoproc.Recordset.EOF Then
        txtbookin.Text = adoproc.Recordset.Fields(1).Value
        txtdatebookin.Text = Format$(adoproc.Recordset.Fields(2).Value, "DD-MM-YYYY")
        txtsupp.Text = adoproc.Recordset.Fields(4).Value
        txtpo.Text = adoproc.Recordset.Fields(5).Value
        txtremark.Text = adoproc.Recordset.Fields(6).Value
        txtini.Text = adoproc.Recordset.Fields(7).Value
        'dgbookin.Visible = True
        'dgtempbookin.Visible = False
        adobookin.RecordSource = "select qty_book_in as 'Qty_Book_In', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_in inner join parts using(part_no) where no_book_in = '" & txtnobookin.Text & "'"
        adobookin.Refresh
        Else
            txtbookin.Text = ""
            txtdatebookin.Text = ""
            txtsupp.Text = ""
            txtpo.Text = ""
            txtremark.Text = ""
            txtini.Text = ""
            adobookin.RecordSource = "select qty_book_in as 'Qty_Book_In', part_no as 'Part_Number', res_pn as 'Res P/N', description as 'Description', type as 'Type', manufacturer as 'Made By' from d_book_in inner join parts using(part_no) where no_book_in = ''"
            adobookin.Refresh
    End If
    
End Sub

Private Sub txtnobookin_GotFocus()
    txtnobookin.BackColor = &HC0FFFF
End Sub

Private Sub txtnobookin_LostFocus()
    txtnobookin.BackColor = &HFFFFFF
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

Private Sub txtsearchbookin_Change()
    adosearch.RecordSource = "select no_book_in as 'No Book In', book_in as 'Book In', date_book_in as 'Date Book In', qty_book_in as 'Qty Book In', part_no as 'Part Number', description as 'Description', no_po as 'No PO', supplier as 'Supplier', remark as 'Remark' from d_book_in inner join book_in using(no_book_in) inner join parts using(part_no) where no_book_in like '" & txtsearchnomor.Text & "' and book_in like '" & txtsearchbookin.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and supplier like '" & txtsearchsupplier.Text & "' and date_book_in between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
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

Private Sub txtsearchsupplier_GotFocus()
    txtsearchsupplier.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchsupplier_LostFocus()
    txtsearchsupplier.BackColor = &HFFFFFF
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

Private Sub txtsearchbookin_GotFocus()
    txtsearchbookin.BackColor = &HC0FFFF
End Sub

Private Sub txtsearchbookin_LostFocus()
    txtsearchbookin.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchnomor_Change()
    adosearch.RecordSource = "select no_book_in as 'No Book In', book_in as 'Book In', date_book_in as 'Date Book In', qty_book_in as 'Qty Book In', part_no as 'Part Number', description as 'Description', no_po as 'No PO', supplier as 'Supplier', remark as 'Remark' from d_book_in inner join book_in using(no_book_in) inner join parts using(part_no) where no_book_in like '" & txtsearchnomor.Text & "' and book_in like '" & txtsearchbookin.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and supplier like '" & txtsearchsupplier.Text & "' and date_book_in between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchparts_Change()
    adosearch.RecordSource = "select no_book_in as 'No Book In', book_in as 'Book In', date_book_in as 'Date Book In', qty_book_in as 'Qty Book In', part_no as 'Part Number', description as 'Description', no_po as 'No PO', supplier as 'Supplier', remark as 'Remark' from d_book_in inner join book_in using(no_book_in) inner join parts using(part_no) where no_book_in like '" & txtsearchnomor.Text & "' and book_in like '" & txtsearchbookin.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and supplier like '" & txtsearchsupplier.Text & "' and date_book_in between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchpo_Change()
    adosearch.RecordSource = "select no_book_in as 'No Book In', book_in as 'Book In', date_book_in as 'Date Book In', qty_book_in as 'Qty Book In', part_no as 'Part Number', description as 'Description', no_po as 'No PO', supplier as 'Supplier', remark as 'Remark' from d_book_in inner join book_in using(no_book_in) inner join parts using(part_no) where no_book_in like '" & txtsearchnomor.Text & "' and book_in like '" & txtsearchbookin.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and supplier like '" & txtsearchsupplier.Text & "' and date_book_in between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchremark_Change()
    adosearch.RecordSource = "select no_book_in as 'No Book In', book_in as 'Book In', date_book_in as 'Date Book In', qty_book_in as 'Qty Book In', part_no as 'Part Number', description as 'Description', no_po as 'No PO', supplier as 'Supplier', remark as 'Remark' from d_book_in inner join book_in using(no_book_in) inner join parts using(part_no) where no_book_in like '" & txtsearchnomor.Text & "' and book_in like '" & txtsearchbookin.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and supplier like '" & txtsearchsupplier.Text & "' and date_book_in between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchsupplier_Change()
    adosearch.RecordSource = "select no_book_in as 'No Book In', book_in as 'Book In', date_book_in as 'Date Book In', qty_book_in as 'Qty Book In', part_no as 'Part Number', description as 'Description', no_po as 'No PO', supplier as 'Supplier', remark as 'Remark' from d_book_in inner join book_in using(no_book_in) inner join parts using(part_no) where no_book_in like '" & txtsearchnomor.Text & "' and book_in like '" & txtsearchbookin.Text & "' and description like '" & txtsearchparts.Text & "' and no_po like '" & txtsearchpo.Text & "' and remark like '" & txtsearchremark.Text & "' and supplier like '" & txtsearchsupplier.Text & "' and date_book_in between '" & Format$(dtfrom, "YYYY/MM/DD") & "' and '" & Format$(dtto, "YYYY/MM/DD") & "'"
    adosearch.Refresh
End Sub

Private Sub txtsupp_GotFocus()
    txtsupp.BackColor = &HC0FFFF
End Sub

Private Sub txtsupp_LostFocus()
    txtsupp.BackColor = &HFFFFFF
End Sub
