VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmreport 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - REPORTS"
   ClientHeight    =   8625
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   13935
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   8625
   ScaleWidth      =   13935
   Begin VB.Frame ffree 
      BackColor       =   &H00FFFFFF&
      Caption         =   "CREATE FREE REPORT"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   240
      TabIndex        =   145
      Top             =   1800
      Visible         =   0   'False
      Width           =   13455
      Begin MSDataGridLib.DataGrid dgproc 
         Bindings        =   "frmreport.frx":0000
         Height          =   3615
         Left            =   240
         TabIndex        =   148
         Top             =   3360
         Width           =   12975
         _ExtentX        =   22886
         _ExtentY        =   6376
         _Version        =   393216
         HeadLines       =   1
         RowHeight       =   17
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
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
      Begin VB.TextBox txtsql 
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
         ForeColor       =   &H00000000&
         Height          =   1695
         Left            =   240
         MultiLine       =   -1  'True
         TabIndex        =   20
         Top             =   840
         Width           =   12975
      End
      Begin VB.CommandButton cmdreport 
         BackColor       =   &H00FFFFFF&
         Caption         =   "View In Report"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   2640
         Width           =   6375
      End
      Begin VB.CommandButton cmdsql 
         BackColor       =   &H00FFFFFF&
         Caption         =   "View In Column"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   2640
         Width           =   6375
      End
      Begin MSAdodcLib.Adodc adoproc 
         Height          =   330
         Left            =   0
         Top             =   2520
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
         Caption         =   "Adodc2"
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
      Begin VB.Label Label59 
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
         Height          =   315
         Left            =   2280
         TabIndex        =   147
         Top             =   405
         Width           =   135
      End
      Begin VB.Label Label58 
         BackStyle       =   0  'Transparent
         Caption         =   "Type SQL Query"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   146
         Top             =   405
         Width           =   2055
      End
   End
   Begin VB.Frame freturnparts 
      BackColor       =   &H00FFFFFF&
      Caption         =   "RETURN PARTS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7215
      Left            =   240
      TabIndex        =   137
      Top             =   1800
      Visible         =   0   'False
      Width           =   13455
      Begin VB.TextBox tdescriptionreturnparts 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   5040
         MaxLength       =   100
         TabIndex        =   17
         Top             =   5520
         Width           =   8175
      End
      Begin VB.OptionButton optreturnpartsparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Parts Description"
         Enabled         =   0   'False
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
         Index           =   2
         Left            =   5040
         TabIndex        =   16
         Top             =   5040
         Width           =   3495
      End
      Begin VB.OptionButton optreturnpartsparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Part Number"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   5040
         TabIndex        =   14
         Top             =   4560
         Width           =   2895
      End
      Begin VB.OptionButton optreturnpartsparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Parts"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   5040
         TabIndex        =   13
         Top             =   4080
         Width           =   1335
      End
      Begin VB.OptionButton optreturnpartssc 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Sales Contract Number"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   5400
         TabIndex        =   11
         Top             =   3600
         Width           =   4215
      End
      Begin VB.OptionButton optreturnpartssc 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Sales Contract Number"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   5400
         TabIndex        =   10
         Top             =   3120
         Value           =   -1  'True
         Width           =   3735
      End
      Begin VB.OptionButton optreturnpartscustomer 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified  Customer"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   4560
         TabIndex        =   8
         Top             =   2520
         Width           =   2655
      End
      Begin VB.OptionButton optreturnpartscustomer 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Customer"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   4560
         TabIndex        =   7
         Top             =   2040
         Width           =   2535
      End
      Begin VB.OptionButton optreturnparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Return Parts Report per Part Number"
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
         Index           =   3
         Left            =   240
         TabIndex        =   6
         Top             =   4080
         Width           =   4575
      End
      Begin VB.OptionButton optreturnparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Return Parts Report per Sales Contract"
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
         Index           =   2
         Left            =   240
         TabIndex        =   5
         Top             =   3120
         Width           =   4935
      End
      Begin VB.OptionButton optreturnparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Return Parts Report per Customer"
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
         Index           =   1
         Left            =   240
         TabIndex        =   4
         Top             =   2040
         Width           =   4215
      End
      Begin VB.OptionButton optreturnparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Detailed Return Parts report per Date"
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
         Index           =   0
         Left            =   240
         TabIndex        =   3
         Top             =   1440
         Width           =   4575
      End
      Begin VB.TextBox treturncustomer 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   7320
         MaxLength       =   50
         TabIndex        =   9
         Top             =   2520
         Width           =   5775
      End
      Begin VB.TextBox tnoscreturnparts 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   9720
         MaxLength       =   12
         TabIndex        =   12
         Top             =   3600
         Width           =   1935
      End
      Begin VB.TextBox tpartnoreturnparts 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   8040
         MaxLength       =   20
         TabIndex        =   15
         Top             =   4560
         Width           =   1695
      End
      Begin VB.CommandButton cmdsearchreturnparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Submit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   6120
         Width           =   6375
      End
      Begin VB.CommandButton cmdclearreturnparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Clear"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   6120
         Width           =   6375
      End
      Begin MSAdodcLib.Adodc adoreturnparts 
         Height          =   330
         Left            =   0
         Top             =   4680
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
         Caption         =   "Adodc2"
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
      Begin MSAdodcLib.Adodc adodreturnparts 
         Height          =   330
         Left            =   0
         Top             =   5040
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
      Begin MSComCtl2.DTPicker tdatereturnparts1 
         Height          =   375
         Left            =   2400
         TabIndex        =   1
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   16777215
         Format          =   64946177
         CurrentDate     =   41108
      End
      Begin MSComCtl2.DTPicker tdatereturnparts2 
         Height          =   375
         Left            =   4440
         TabIndex        =   2
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   16777215
         Format          =   64946177
         CurrentDate     =   41108
      End
      Begin VB.Label Label56 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3960
         TabIndex        =   144
         Top             =   405
         Width           =   495
      End
      Begin VB.Label Label55 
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
         Height          =   315
         Left            =   240
         TabIndex        =   143
         Top             =   405
         Width           =   2055
      End
      Begin VB.Label Label54 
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
         Height          =   315
         Left            =   2280
         TabIndex        =   142
         Top             =   405
         Width           =   135
      End
      Begin VB.Label Label48 
         BackStyle       =   0  'Transparent
         Caption         =   "Return Parts Report Options :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   141
         Top             =   960
         Width           =   3495
      End
      Begin VB.Label Label47 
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
         Height          =   315
         Left            =   5160
         TabIndex        =   140
         Top             =   3120
         Width           =   135
      End
      Begin VB.Label Label46 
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
         Height          =   315
         Left            =   4440
         TabIndex        =   139
         Top             =   2040
         Width           =   135
      End
      Begin VB.Label Label45 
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
         Height          =   315
         Left            =   4920
         TabIndex        =   138
         Top             =   4080
         Width           =   135
      End
   End
   Begin VB.Frame fbookout 
      BackColor       =   &H00FFFFFF&
      Caption         =   "BOOK OUT"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7215
      Left            =   240
      TabIndex        =   129
      Top             =   1800
      Visible         =   0   'False
      Width           =   13455
      Begin VB.CommandButton cmdclearbookout 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Clear"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   6120
         Width           =   6375
      End
      Begin VB.CommandButton cmdsearchbookout 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Submit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   40
         Top             =   6120
         Width           =   6375
      End
      Begin VB.TextBox tpartnobookout 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   7800
         MaxLength       =   20
         TabIndex        =   37
         Top             =   4560
         Width           =   1695
      End
      Begin VB.TextBox tnosc 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   9240
         MaxLength       =   12
         TabIndex        =   34
         Top             =   3600
         Width           =   1935
      End
      Begin VB.TextBox tcustomer 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   6960
         MaxLength       =   50
         TabIndex        =   31
         Top             =   2520
         Width           =   6135
      End
      Begin VB.OptionButton optbookout 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Detailed Book Out Report per Date"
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
         Index           =   0
         Left            =   240
         TabIndex        =   25
         Top             =   1440
         Width           =   4335
      End
      Begin VB.OptionButton optbookout 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Book Out Report per Customer"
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
         Index           =   1
         Left            =   240
         TabIndex        =   26
         Top             =   2040
         Width           =   3855
      End
      Begin VB.OptionButton optbookout 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Book Out Report per Sales Contract"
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
         Index           =   2
         Left            =   240
         TabIndex        =   27
         Top             =   3120
         Width           =   4455
      End
      Begin VB.OptionButton optbookout 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Book Out Report per Part Number"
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
         Index           =   3
         Left            =   240
         TabIndex        =   28
         Top             =   4080
         Width           =   4215
      End
      Begin VB.OptionButton optbookoutcustomer 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Customer"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   4320
         TabIndex        =   29
         Top             =   2040
         Width           =   2535
      End
      Begin VB.OptionButton optbookoutcustomer 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified  Customer"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   4320
         TabIndex        =   30
         Top             =   2520
         Width           =   2655
      End
      Begin VB.OptionButton optbookoutsc 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Sales Contract Number"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   5040
         TabIndex        =   32
         Top             =   3120
         Value           =   -1  'True
         Width           =   3735
      End
      Begin VB.OptionButton optbookoutsc 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Sales Contract Number"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   5040
         TabIndex        =   33
         Top             =   3600
         Width           =   4215
      End
      Begin VB.OptionButton optbookoutparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Parts"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   4800
         TabIndex        =   35
         Top             =   4080
         Width           =   1335
      End
      Begin VB.OptionButton optbookoutparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Part Number"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   4800
         TabIndex        =   36
         Top             =   4560
         Width           =   2895
      End
      Begin VB.OptionButton optbookoutparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Parts Description"
         Enabled         =   0   'False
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
         Index           =   2
         Left            =   4800
         TabIndex        =   38
         Top             =   5040
         Width           =   3495
      End
      Begin VB.TextBox tdescriptionbookout 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   5040
         MaxLength       =   100
         TabIndex        =   39
         Top             =   5520
         Width           =   8175
      End
      Begin MSAdodcLib.Adodc adobookout 
         Height          =   330
         Left            =   0
         Top             =   4680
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
         Caption         =   "Adodc2"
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
      Begin MSAdodcLib.Adodc adodbookout 
         Height          =   330
         Left            =   0
         Top             =   5040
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
      Begin MSComCtl2.DTPicker tdatebookout1 
         Height          =   375
         Left            =   2160
         TabIndex        =   23
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   16777215
         Format          =   64946177
         CurrentDate     =   41108
      End
      Begin MSComCtl2.DTPicker tdatebookout2 
         Height          =   375
         Left            =   4200
         TabIndex        =   24
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   16777215
         Format          =   64946177
         CurrentDate     =   41108
      End
      Begin VB.Label Label43 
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
         Height          =   315
         Left            =   4560
         TabIndex        =   136
         Top             =   4080
         Width           =   135
      End
      Begin VB.Label Label41 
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
         Height          =   315
         Left            =   4080
         TabIndex        =   135
         Top             =   2040
         Width           =   135
      End
      Begin VB.Label Label40 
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
         Height          =   315
         Left            =   4680
         TabIndex        =   134
         Top             =   3120
         Width           =   135
      End
      Begin VB.Label Label39 
         BackStyle       =   0  'Transparent
         Caption         =   "Book Out Report Options :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   133
         Top             =   960
         Width           =   2895
      End
      Begin VB.Label Label38 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   132
         Top             =   405
         Width           =   135
      End
      Begin VB.Label Label37 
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
         Height          =   315
         Left            =   240
         TabIndex        =   131
         Top             =   405
         Width           =   1815
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3720
         TabIndex        =   130
         Top             =   405
         Width           =   495
      End
   End
   Begin VB.Frame fbookin 
      BackColor       =   &H00FFFFFF&
      Caption         =   "BOOK IN"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7215
      Left            =   240
      TabIndex        =   112
      Top             =   1800
      Visible         =   0   'False
      Width           =   13455
      Begin VB.TextBox tdescriptionbookin 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   5040
         MaxLength       =   100
         TabIndex        =   58
         Top             =   5520
         Width           =   8175
      End
      Begin VB.OptionButton optbookinparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Parts Description"
         Enabled         =   0   'False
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
         Index           =   2
         Left            =   4800
         TabIndex        =   57
         Top             =   5040
         Width           =   3495
      End
      Begin VB.OptionButton optbookinparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Part Number"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   4800
         TabIndex        =   55
         Top             =   4560
         Width           =   2895
      End
      Begin VB.OptionButton optbookinparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Parts"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   4800
         TabIndex        =   54
         Top             =   4080
         Width           =   1335
      End
      Begin VB.OptionButton optbookinpo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Purchase Order Number"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   5040
         TabIndex        =   52
         Top             =   3600
         Width           =   4215
      End
      Begin VB.OptionButton optbookinpo 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Purchase Order Number"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   5040
         TabIndex        =   51
         Top             =   3120
         Value           =   -1  'True
         Width           =   3735
      End
      Begin VB.OptionButton optbookinsupplier 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Specified Supplier"
         Enabled         =   0   'False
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
         Index           =   1
         Left            =   4320
         TabIndex        =   49
         Top             =   2520
         Width           =   2655
      End
      Begin VB.OptionButton optbookinsupplier 
         BackColor       =   &H00FFFFFF&
         Caption         =   "All Supplier"
         Enabled         =   0   'False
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
         Index           =   0
         Left            =   4320
         TabIndex        =   48
         Top             =   2040
         Width           =   2535
      End
      Begin VB.OptionButton optbookin 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Book In Report per Part Number"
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
         Index           =   3
         Left            =   240
         TabIndex        =   47
         Top             =   4080
         Width           =   4095
      End
      Begin VB.OptionButton optbookin 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Book In Report per Purchase Order"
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
         Index           =   2
         Left            =   240
         TabIndex        =   46
         Top             =   3120
         Width           =   4335
      End
      Begin VB.OptionButton optbookin 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Book In Report per Supplier"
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
         Index           =   1
         Left            =   240
         TabIndex        =   45
         Top             =   2040
         Width           =   3855
      End
      Begin VB.OptionButton optbookin 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Detailed Book In Report per Date"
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
         Index           =   0
         Left            =   240
         TabIndex        =   44
         Top             =   1440
         Width           =   4335
      End
      Begin MSAdodcLib.Adodc adobookin 
         Height          =   330
         Left            =   0
         Top             =   4680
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
         Caption         =   "Adodc2"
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
      Begin MSAdodcLib.Adodc adodbookin 
         Height          =   330
         Left            =   0
         Top             =   5040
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
      Begin MSComCtl2.DTPicker tdatebookin1 
         Height          =   375
         Left            =   2160
         TabIndex        =   42
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   16777215
         Format          =   64946177
         CurrentDate     =   41108
      End
      Begin VB.TextBox tsupplier 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   6960
         MaxLength       =   50
         TabIndex        =   50
         Top             =   2520
         Width           =   6135
      End
      Begin VB.TextBox tnopo 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   9240
         MaxLength       =   12
         TabIndex        =   53
         Top             =   3600
         Width           =   1935
      End
      Begin VB.TextBox tpartnobookin 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   7800
         MaxLength       =   20
         TabIndex        =   56
         Top             =   4560
         Width           =   1695
      End
      Begin VB.CommandButton cmdsearchbookin 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Submit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   59
         Top             =   6120
         Width           =   6375
      End
      Begin VB.CommandButton cmdclearbookin 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Clear"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   60
         Top             =   6120
         Width           =   6375
      End
      Begin MSComCtl2.DTPicker tdatebookin2 
         Height          =   375
         Left            =   4200
         TabIndex        =   43
         Top             =   360
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         CalendarBackColor=   16777215
         Format          =   64946177
         CurrentDate     =   41108
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3720
         TabIndex        =   119
         Top             =   405
         Width           =   495
      End
      Begin VB.Label Label51 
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
         Height          =   315
         Left            =   240
         TabIndex        =   118
         Top             =   405
         Width           =   1935
      End
      Begin VB.Label Label50 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   117
         Top             =   405
         Width           =   135
      End
      Begin VB.Label Label49 
         BackStyle       =   0  'Transparent
         Caption         =   "Book In Report Options :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   116
         Top             =   960
         Width           =   2895
      End
      Begin VB.Label Label44 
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
         Height          =   315
         Left            =   4680
         TabIndex        =   115
         Top             =   3120
         Width           =   135
      End
      Begin VB.Label Label42 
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
         Height          =   315
         Left            =   4080
         TabIndex        =   114
         Top             =   2040
         Width           =   135
      End
      Begin VB.Label Label36 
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
         Height          =   315
         Left            =   4560
         TabIndex        =   113
         Top             =   4080
         Width           =   135
      End
   End
   Begin VB.Frame fuser 
      BackColor       =   &H00FFFFFF&
      Caption         =   "USER"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Left            =   240
      TabIndex        =   120
      Top             =   1800
      Visible         =   0   'False
      Width           =   13455
      Begin VB.TextBox tpassword 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   6
         TabIndex        =   62
         Top             =   840
         Width           =   1095
      End
      Begin VB.TextBox tusertype 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   5
         TabIndex        =   63
         Top             =   1320
         Width           =   855
      End
      Begin VB.CommandButton cmdclearuser 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Clear"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   66
         Top             =   1320
         Width           =   9855
      End
      Begin VB.CommandButton cmdsearchuser 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Submit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   3360
         Style           =   1  'Graphical
         TabIndex        =   65
         Top             =   360
         Width           =   9855
      End
      Begin VB.TextBox tini 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   2
         TabIndex        =   64
         Top             =   1800
         Width           =   495
      End
      Begin VB.TextBox tusername 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   5
         TabIndex        =   61
         Top             =   360
         Width           =   855
      End
      Begin MSAdodcLib.Adodc adouser 
         Height          =   330
         Left            =   0
         Top             =   2160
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
         Caption         =   "Adodc2"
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
      Begin VB.Label Label53 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   128
         Top             =   1850
         Width           =   135
      End
      Begin VB.Label Label52 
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
         Height          =   315
         Left            =   240
         TabIndex        =   127
         Top             =   1850
         Width           =   1815
      End
      Begin VB.Label Label35 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   126
         Top             =   1370
         Width           =   135
      End
      Begin VB.Label Label34 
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
         Height          =   315
         Left            =   240
         TabIndex        =   125
         Top             =   1370
         Width           =   1815
      End
      Begin VB.Label Label33 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   124
         Top             =   885
         Width           =   135
      End
      Begin VB.Label Label32 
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
         Height          =   315
         Left            =   240
         TabIndex        =   123
         Top             =   885
         Width           =   1815
      End
      Begin VB.Label Label31 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   122
         Top             =   405
         Width           =   135
      End
      Begin VB.Label Label30 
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
         Height          =   315
         Left            =   240
         TabIndex        =   121
         Top             =   405
         Width           =   1815
      End
   End
   Begin VB.Frame fparts 
      BackColor       =   &H00FFFFFF&
      Caption         =   "PARTS"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   7215
      Left            =   240
      TabIndex        =   87
      Top             =   1800
      Visible         =   0   'False
      Width           =   13455
      Begin VB.OptionButton optparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Reports View (For Final Summary Purpose)"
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
         Index           =   1
         Left            =   4560
         TabIndex        =   81
         Top             =   5640
         Width           =   5655
      End
      Begin VB.OptionButton optparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Column View"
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
         Index           =   0
         Left            =   2160
         TabIndex        =   80
         Top             =   5640
         Value           =   -1  'True
         Width           =   2175
      End
      Begin VB.CommandButton cmdclear 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Clear"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   6840
         Style           =   1  'Graphical
         TabIndex        =   83
         Top             =   6120
         Width           =   6375
      End
      Begin VB.TextBox tstock2 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   4440
         MaxLength       =   20
         TabIndex        =   77
         Top             =   4200
         Width           =   1695
      End
      Begin VB.TextBox tminstock2 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   4440
         MaxLength       =   20
         TabIndex        =   75
         Top             =   3720
         Width           =   1695
      End
      Begin VB.CommandButton cmdsearchparts 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Submit"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   240
         Style           =   1  'Graphical
         TabIndex        =   82
         Top             =   6120
         Width           =   6375
      End
      Begin VB.TextBox tremark 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   100
         TabIndex        =   79
         Top             =   5160
         Width           =   7695
      End
      Begin VB.TextBox tinitial 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   78
         Top             =   4680
         Width           =   495
      End
      Begin VB.TextBox tstock1 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   76
         Top             =   4200
         Width           =   1695
      End
      Begin VB.TextBox tminstock1 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   74
         Top             =   3720
         Width           =   1695
      End
      Begin VB.TextBox tenginetype 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   73
         Top             =   3240
         Width           =   3255
      End
      Begin VB.TextBox tlocation 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   72
         Top             =   2760
         Width           =   3255
      End
      Begin VB.TextBox tmanufacturer 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   71
         Top             =   2280
         Width           =   3255
      End
      Begin VB.TextBox ttype 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   20
         TabIndex        =   70
         Top             =   1800
         Width           =   3255
      End
      Begin VB.TextBox tdescription 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   100
         TabIndex        =   69
         Top             =   1320
         Width           =   7695
      End
      Begin VB.TextBox trespn 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   15
         TabIndex        =   68
         Top             =   840
         Width           =   2415
      End
      Begin VB.TextBox tpartno 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   67
         Top             =   360
         Width           =   1695
      End
      Begin MSAdodcLib.Adodc adoparts 
         Height          =   330
         Left            =   0
         Top             =   6480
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
      Begin VB.Label Label29 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3960
         TabIndex        =   111
         Top             =   4230
         Width           =   375
      End
      Begin VB.Label Label28 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "to"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3960
         TabIndex        =   110
         Top             =   3750
         Width           =   375
      End
      Begin VB.Label Label27 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   109
         Top             =   5200
         Width           =   135
      End
      Begin VB.Label Label26 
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
         Height          =   315
         Left            =   240
         TabIndex        =   108
         Top             =   5200
         Width           =   1815
      End
      Begin VB.Label Label25 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   107
         Top             =   4720
         Width           =   135
      End
      Begin VB.Label Label24 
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
         Height          =   315
         Left            =   240
         TabIndex        =   106
         Top             =   4720
         Width           =   1815
      End
      Begin VB.Label Label23 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   105
         Top             =   4250
         Width           =   135
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Stock"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   104
         Top             =   4250
         Width           =   1815
      End
      Begin VB.Label Label21 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   103
         Top             =   3750
         Width           =   135
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Min Stock"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   102
         Top             =   3750
         Width           =   1815
      End
      Begin VB.Label Label19 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   101
         Top             =   3280
         Width           =   135
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Engine Type"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   100
         Top             =   3280
         Width           =   1815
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
         Height          =   315
         Left            =   2040
         TabIndex        =   99
         Top             =   2800
         Width           =   135
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Location"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   98
         Top             =   2800
         Width           =   1815
      End
      Begin VB.Label Label15 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   97
         Top             =   2320
         Width           =   135
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Made By"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   96
         Top             =   2320
         Width           =   1815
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
         Height          =   315
         Left            =   2040
         TabIndex        =   95
         Top             =   1850
         Width           =   135
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Type"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   94
         Top             =   1850
         Width           =   1815
      End
      Begin VB.Label Label11 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   93
         Top             =   1370
         Width           =   135
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Description"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   92
         Top             =   1370
         Width           =   1815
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
         Height          =   315
         Left            =   2040
         TabIndex        =   91
         Top             =   885
         Width           =   135
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Res P/N"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   90
         Top             =   885
         Width           =   1815
      End
      Begin VB.Label Label6 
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
         Height          =   315
         Left            =   2040
         TabIndex        =   89
         Top             =   405
         Width           =   135
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Part Number"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   240
         TabIndex        =   88
         Top             =   405
         Width           =   1815
      End
   End
   Begin VB.ComboBox cmbsource 
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      ItemData        =   "frmreport.frx":0016
      Left            =   1800
      List            =   "frmreport.frx":002C
      TabIndex        =   0
      Top             =   1320
      Width           =   2055
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Source"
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
      TabIndex        =   86
      Top             =   1320
      Width           =   1215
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
      Height          =   375
      Left            =   1560
      TabIndex        =   85
      Top             =   1320
      Width           =   135
   End
   Begin VB.Line Line1 
      BorderWidth     =   5
      X1              =   240
      X2              =   13680
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "R E P O R T S"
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
      Left            =   360
      TabIndex        =   84
      Top             =   120
      Width           =   13215
   End
End
Attribute VB_Name = "frmreport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmbsource_Click()
    If cmbsource.Text = "Parts" Then
        fparts.Visible = True
        fbookin.Visible = False
        fbookout.Visible = False
        freturnparts.Visible = False
        fuser.Visible = False
        ffree.Visible = False
        frmreport.Height = 9735
        fparts.Left = 240
        fparts.Top = 1800
        ElseIf cmbsource.Text = "Book In" Then
            fparts.Visible = False
            fbookin.Visible = True
            fbookout.Visible = False
            freturnparts.Visible = False
            fuser.Visible = False
            ffree.Visible = False
            frmreport.Height = 9735
            fbookin.Left = 240
            fbookin.Top = 1800
            ElseIf cmbsource.Text = "Book Out" Then
                fparts.Visible = False
                fbookin.Visible = False
                fbookout.Visible = True
                freturnparts.Visible = False
                fuser.Visible = False
                ffree.Visible = False
                frmreport.Height = 9735
                fbookout.Left = 240
                fbookout.Top = 1800
                ElseIf cmbsource.Text = "Return Parts" Then
                    fparts.Visible = False
                    fbookin.Visible = False
                    fbookout.Visible = False
                    freturnparts.Visible = True
                    fuser.Visible = False
                    ffree.Visible = False
                    frmreport.Height = 9735
                    freturnparts.Left = 240
                    freturnparts.Top = 1800
                    ElseIf cmbsource.Text = "User" Then
                        fparts.Visible = False
                        fbookin.Visible = False
                        fbookout.Visible = False
                        freturnparts.Visible = False
                        fuser.Visible = True
                        ffree.Visible = False
                        frmreport.Height = 5055
                        fuser.Left = 240
                        fuser.Top = 1800
                        ElseIf cmbsource.Text = "Free Report" Then
                            fparts.Visible = False
                            fbookin.Visible = False
                            fbookout.Visible = False
                            freturnparts.Visible = False
                            fuser.Visible = False
                            ffree.Visible = True
                            ffree.Height = 3375
                            frmreport.Height = 5895
                            ffree.Left = 240
                            ffree.Top = 1800
    End If
End Sub

Private Sub cmdclear_Click()
    tpartno.Text = ""
    trespn.Text = ""
    tdescription.Text = ""
    ttype.Text = ""
    tmanufacturer.Text = ""
    tlocation.Text = ""
    tenginetype.Text = ""
    tinitial.Text = ""
    tremark.Text = ""
    tminstock1.Text = ""
    tminstock2.Text = ""
    tstock1.Text = ""
    tstock2.Text = ""
End Sub

Private Sub cmdclearbookin_Click()
    tsupplier.Text = ""
    tnopo.Text = ""
    tpartnobookin.Text = ""
    tdescriptionbookin.Text = ""
    optbookin(0).Value = True
End Sub

Private Sub cmdclearbookout_Click()
    tcustomer.Text = ""
    tnosc.Text = ""
    tpartnobookout.Text = ""
    tdescriptionbookout.Text = ""
    optbookout(0).Value = True
End Sub

Private Sub cmdclearreturnparts_Click()
    treturncustomer.Text = ""
    tnoscreturnparts.Text = ""
    tpartnoreturnparts.Text = ""
    tdescriptionreturnparts.Text = ""
    optreturnparts(0).Value = True
End Sub

Private Sub cmdclearuser_Click()
    tusername.Text = ""
    tpassword.Text = ""
    tusertype.Text = ""
    tini.Text = ""
End Sub

Private Sub cmdreport_Click()
    ffree.Height = 3375
    frmreport.Height = 5895
End Sub

Private Sub cmdsearchbookin_Click()
    If (optbookinsupplier(1).Value = True) And tsupplier.Text = "" Then
        tsupplier.Text = "%"
    End If
    If (optbookinpo(1).Value = True) And tnopo.Text = "" Then
        tnopo.Text = "%"
    End If
    If (optbookinparts(1).Value = True) And tpartnobookin.Text = "" Then
        tpartnobookin.Text = "%"
    End If
    If (optbookinparts(2).Value = True) And tdescriptionbookin.Text = "" Then
        tdescriptionbookin.Text = "%"
    End If
    adobookin.RecordSource = "select * from book_in"
    adobookin.Refresh
    adodbookin.RecordSource = "select * from d_book_in"
    adodbookin.Refresh
    tsupplier.Text = ""
    tnopo.Text = ""
    tpartnobookin.Text = ""
    tdescriptionbookin.Text = ""
    optbookin(0).Value = True
End Sub

Private Sub cmdsearchbookout_Click()
    If (optbookoutcustomer(1).Value = True) And tcustomer.Text = "" Then
        tcustomer.Text = "%"
    End If
    If (optbookoutsc(1).Value = True) And tnosc.Text = "" Then
        tnosc.Text = "%"
    End If
    If (optbookoutparts(1).Value = True) And tpartnobookout.Text = "" Then
        tpartnobookout.Text = "%"
    End If
    If (optbookoutparts(2).Value = True) And tdescriptionbookout.Text = "" Then
        tdescriptionbookout.Text = "%"
    End If
    adobookout.RecordSource = "select * from book_out"
    adobookout.Refresh
    adodbookout.RecordSource = "select * from d_book_out"
    adodbookout.Refresh
    tcustomer.Text = ""
    tnosc.Text = ""
    tpartnobookout.Text = ""
    tdescriptionbookout.Text = ""
    optbookout(0).Value = True
End Sub

Private Sub cmdsearchparts_Click()
    If tpartno.Text = "" Then
        tpartno.Text = "%"
    End If
    If trespn.Text = "" Then
        trespn.Text = "%"
    End If
    If tdescription.Text = "" Then
        tdescription.Text = "%"
    End If
    If ttype.Text = "" Then
        ttype.Text = "%"
    End If
    If tmanufacturer.Text = "" Then
        tmanufacturer.Text = "%"
    End If
    If tlocation.Text = "" Then
        tlocation.Text = "%"
    End If
    If tenginetype.Text = "" Then
        tenginetype.Text = "%"
    End If
    If tinitial.Text = "" Then
        tinitial.Text = "%"
    End If
    If tremark.Text = "" Then
        tremark.Text = "%"
    End If
    If tminstock1.Text = "" Then
        tminstock1.Text = "0"
    End If
    If tminstock2.Text = "" Then
        tminstock2.Text = "9999999999"
    End If
    If tstock1.Text = "" Then
        tstock1.Text = "0"
    End If
    If tstock2.Text = "" Then
        tstock2.Text = "9999999999"
    End If
    adoparts.RecordSource = "select * from parts where part_no like '" & tpartno.Text & "' and res_pn like '" & trespn.Text & "' and description like '" & tdescription.Text & "' and type like '" & ttype.Text & "' and manufacturer like '" & tmanufacturer.Text & "' and location like '" & tlocation.Text & "' and engine_type like '" & tenginetype.Text & "' and min_stock between '" & tminstock1.Text & "' and '" & tminstock2.Text & "' and stock between '" & tstock1.Text & "' and '" & tstock2.Text & "' and remark like '" & tremark.Text & "' and initial like '" & tinitial.Text & "'"
    adoparts.Refresh
    If optparts(0).Value = True Then
        
        ElseIf optparts(1).Value = True Then
            
    End If
    tpartno.Text = ""
    trespn.Text = ""
    tdescription.Text = ""
    ttype.Text = ""
    tmanufacturer.Text = ""
    tlocation.Text = ""
    tenginetype.Text = ""
    tinitial.Text = ""
    tremark.Text = ""
    tminstock1.Text = ""
    tminstock2.Text = ""
    tstock1.Text = ""
    tstock2.Text = ""
    
End Sub

Private Sub cmdsearchreturnparts_Click()
    If (optreturnpartscustomer(1).Value = True) And treturncustomer.Text = "" Then
        tcustomer.Text = "%"
    End If
    If (optreturnpartssc(1).Value = True) And tnoscreturnparts.Text = "" Then
        tnoscreturnparts.Text = "%"
    End If
    If (optreturnpartsparts(1).Value = True) And tpartnoreturnparts.Text = "" Then
        tpartnoreturnparts.Text = "%"
    End If
    If (optreturnpartsparts(2).Value = True) And tdescriptionreturnparts.Text = "" Then
        tdescriptionreturnparts.Text = "%"
    End If
    adoreturnparts.RecordSource = "select * from return_parts"
    adoreturnparts.Refresh
    adodreturnparts.RecordSource = "select * from d_return_parts"
    adodreturnparts.Refresh
    treturncustomer.Text = ""
    tnoscreturnparts.Text = ""
    tpartnoreturnparts.Text = ""
    tdescriptionreturnparts.Text = ""
    optreturnparts(0).Value = True
End Sub

Private Sub cmdsearchuser_Click()
    If tusername.Text = "" Then
        tusername = "%"
    End If
    If tpassword.Text = "" Then
        tpassword = "%"
    End If
    If tusertype.Text = "" Then
        tusertype = "%"
    End If
    If tini.Text = "" Then
        tini = "%"
    End If
    DataEnvironment.rsuser.Open "select * from user where user_name like '" & tusername.Text & "' and password like '" & tpassword.Text & "' and user_type like '" & tusertype.Text & "' and initial like '" & tini.Text & "' order by user_name;"
    DataEnvironment.rsuser.Requery
    adouser.RecordSource = "select * from user where user_name like '" & tusername.Text & "' and password like '" & tpassword.Text & "' and user_type like '" & tusertype.Text & "' and initial like '" & tini.Text & "' order by user_name"
    adouser.Refresh
    tusername.Text = ""
    tpassword.Text = ""
    tusertype.Text = ""
    tini.Text = ""
    user_report.Show
    reportuser.Show
    Unload Me
End Sub

Private Sub cmdsql_Click()
    adoproc.RecordSource = txtsql.Text
    adoproc.Refresh
    If Not adoproc.Recordset.EOF Then
        frmreport.Height = 9735
        ffree.Height = 7215
        Else
            MsgBox "SQL Query contains errors", vbOKOnly, "Error"
            ffree.Height = 3375
            frmreport.Height = 5895
    End If
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
    
    adoparts.ConnectionString = s
    adoparts.CommandType = adCmdText
    
    adouser.ConnectionString = s
    adouser.CommandType = adCmdText
    
    adoproc.ConnectionString = s
    adoproc.CommandType = adCmdText
    
    adobookin.ConnectionString = s
    adobookin.CommandType = adCmdText
    
    adodbookin.ConnectionString = s
    adodbookin.CommandType = adCmdText
    
    adobookout.ConnectionString = s
    adobookout.CommandType = adCmdText
    
    adodbookout.ConnectionString = s
    adodbookout.CommandType = adCmdText
    
    adoreturnparts.ConnectionString = s
    adoreturnparts.CommandType = adCmdText
    
    adodreturnparts.ConnectionString = s
    adodreturnparts.CommandType = adCmdText
End Sub

Private Sub optalmost_Click(Index As Integer)
    Select Case Index
        Case 0:
            txtminstock.Visible = False
            txtalmostdiff.Visible = True
            txtalmostdiff.Text = ""
            txtalmostdiff.SetFocus
            txtalmostabove.Visible = False
            txtalmostunder.Visible = False
            txtalmostbetween.Visible = False
        Case 1:
            txtminstock.Visible = False
            txtalmostdiff.Visible = False
            txtalmostabove.Visible = True
            txtalmostabove.Text = ""
            txtalmostabove.SetFocus
            txtalmostunder.Visible = False
            txtalmostbetween.Visible = False
        Case 2:
            txtminstock.Visible = False
            txtalmostdiff.Visible = False
            txtalmostabove.Visible = False
            txtalmostunder.Visible = True
            txtalmostunder.Text = ""
            txtalmostunder.SetFocus
            txtalmostbetween.Visible = False
        Case 3:
            txtminstock.Visible = False
            txtalmostdiff.Visible = False
            txtalmostabove.Visible = False
            txtalmostunder.Visible = False
            txtalmostbetween.Visible = True
            txtalmostbetween.Text = ""
            txtalmostbetween.SetFocus
    End Select
End Sub

Private Sub optminstock_Click(Index As Integer)
'    Select Case Index
'        Case 0:
'            txtminstock.Visible = True
'            txtminstock.Text = ""
'            txtminstock.SetFocus
'            optalmost(0).Visible = False
'            txtalmostdiff.Visible = False
'            optalmost(1).Visible = False
'            txtalmostabove.Visible = False
'            optalmost(2).Visible = False
'            txtalmostunder.Visible = False
'            optalmost(3).Visible = False
'            txtalmostbetween.Visible = False
'        Case 1:
'            txtminstock.Visible = False
'            optalmost(0).Visible = True
'            txtalmostdiff.Visible = False
'            optalmost(1).Visible = True
'            txtalmostabove.Visible = False
'            optalmost(2).Visible = True
'            txtalmostunder.Visible = False
'            optalmost(3).Visible = True
'            txtalmostbetween.Visible = False
'    End Select
End Sub

Private Sub optbookin_Click(Index As Integer)
    Select Case Index
        Case 0:
            optbookinsupplier(0).Enabled = False
            optbookinsupplier(1).Enabled = False
            tsupplier.Enabled = False
            optbookinpo(0).Enabled = False
            optbookinpo(1).Enabled = False
            tnopo.Enabled = False
            optbookinparts(0).Enabled = False
            optbookinparts(1).Enabled = False
            optbookinparts(2).Enabled = False
            tpartnobookin.Enabled = False
            tdescriptionbookin.Enabled = False
        Case 1:
            optbookinsupplier(0).Enabled = True
            optbookinsupplier(1).Enabled = True
            optbookinsupplier(0).Value = True
            tsupplier.Enabled = False
            optbookinpo(0).Enabled = False
            optbookinpo(1).Enabled = False
            tnopo.Enabled = False
            optbookinparts(0).Enabled = False
            optbookinparts(1).Enabled = False
            optbookinparts(2).Enabled = False
            tpartnobookin.Enabled = False
            tdescriptionbookin.Enabled = False
        Case 2:
            optbookinsupplier(0).Enabled = False
            optbookinsupplier(1).Enabled = False
            tsupplier.Enabled = False
            optbookinpo(0).Enabled = True
            optbookinpo(1).Enabled = True
            optbookinpo(0).Value = True
            tnopo.Enabled = False
            optbookinparts(0).Enabled = False
            optbookinparts(1).Enabled = False
            optbookinparts(2).Enabled = False
            tpartnobookin.Enabled = False
            tdescriptionbookin.Enabled = False
        Case 3:
            optbookinsupplier(0).Enabled = False
            optbookinsupplier(1).Enabled = False
            tsupplier.Enabled = False
            optbookinpo(0).Enabled = False
            optbookinpo(1).Enabled = False
            tnopo.Enabled = False
            optbookinparts(0).Enabled = True
            optbookinparts(1).Enabled = True
            optbookinparts(2).Enabled = True
            optbookinparts(0).Value = True
            tpartnobookin.Enabled = False
            tdescriptionbookin.Enabled = False
    End Select
End Sub

Private Sub optbookinsupplier_Click(Index As Integer)
    Select Case Index
        Case 0:
            tsupplier.Enabled = False
        Case 1:
            tsupplier.Enabled = True
    End Select
End Sub

Private Sub optbookinparts_Click(Index As Integer)
    Select Case Index
        Case 0:
            tpartnobookin.Enabled = False
            tdescriptionbookin.Enabled = False
        Case 1:
            tpartnobookin.Enabled = True
            tdescriptionbookin.Enabled = False
        Case 2:
            tpartnobookin.Enabled = False
            tdescriptionbookin.Enabled = True
    End Select
End Sub

Private Sub optbookinpo_Click(Index As Integer)
    Select Case Index
        Case 0:
            tnopo.Enabled = False
        Case 1:
            tnopo.Enabled = True
    End Select
End Sub

Private Sub optupdate_Click(Index As Integer)
    Select Case Index
        Case 0:
            txtupdatename.Visible = True
            txtupdatename.Text = ""
            txtupdatename.SetFocus
            txtupdateini.Visible = False
        Case 1:
            txtupdatename.Visible = False
            txtupdateini.Visible = True
            txtupdateini.Text = ""
            txtupdateini.SetFocus
    End Select
End Sub

Private Sub optbookout_Click(Index As Integer)
    Select Case Index
        Case 0:
            optbookoutcustomer(0).Enabled = False
            optbookoutcustomer(1).Enabled = False
            tcustomer.Enabled = False
            optbookoutsc(0).Enabled = False
            optbookoutsc(1).Enabled = False
            tnosc.Enabled = False
            optbookoutparts(0).Enabled = False
            optbookoutparts(1).Enabled = False
            optbookoutparts(2).Enabled = False
            tpartnobookout.Enabled = False
            tdescriptionbookout.Enabled = False
        Case 1:
            optbookoutcustomer(0).Enabled = True
            optbookoutcustomer(1).Enabled = True
            optbookoutcustomer(0).Value = True
            tcustomer.Enabled = False
            optbookoutsc(0).Enabled = False
            optbookoutsc(1).Enabled = False
            tnosc.Enabled = False
            optbookoutparts(0).Enabled = False
            optbookoutparts(1).Enabled = False
            optbookoutparts(2).Enabled = False
            tpartnobookout.Enabled = False
            tdescriptionbookout.Enabled = False
        Case 2:
            optbookoutcustomer(0).Enabled = False
            optbookoutcustomer(1).Enabled = False
            tcustomer.Enabled = False
            optbookoutsc(0).Enabled = True
            optbookoutsc(1).Enabled = True
            optbookoutsc(0).Value = True
            tnosc.Enabled = False
            optbookoutparts(0).Enabled = False
            optbookoutparts(1).Enabled = False
            optbookoutparts(2).Enabled = False
            tpartnobookout.Enabled = False
            tdescriptionbookout.Enabled = False
        Case 3:
            optbookoutcustomer(0).Enabled = False
            optbookoutcustomer(1).Enabled = False
            tcustomer.Enabled = False
            optbookoutsc(0).Enabled = False
            optbookoutsc(1).Enabled = False
            tnosc.Enabled = False
            optbookoutparts(0).Enabled = True
            optbookoutparts(1).Enabled = True
            optbookoutparts(2).Enabled = True
            optbookoutparts(0).Value = True
            tpartnobookout.Enabled = False
            tdescriptionbookout.Enabled = False
    End Select
End Sub

Private Sub optbookoutcustomer_Click(Index As Integer)
        Select Case Index
        Case 0:
            tcustomer.Enabled = False
        Case 1:
            tcustomer.Enabled = True
    End Select
End Sub

Private Sub optbookoutparts_Click(Index As Integer)
    Select Case Index
        Case 0:
            tpartnobookout.Enabled = False
            tdescriptionbookout.Enabled = False
        Case 1:
            tpartnobookout.Enabled = True
            tdescriptionbookout.Enabled = False
        Case 2:
            tpartnobookout.Enabled = False
            tdescriptionbookout.Enabled = True
    End Select
End Sub

Private Sub optbookoutsc_Click(Index As Integer)
    Select Case Index
        Case 0:
            tnosc.Enabled = False
        Case 1:
            tnosc.Enabled = True
    End Select
End Sub

Private Sub optreturnparts_Click(Index As Integer)
    Select Case Index
        Case 0:
            optreturnpartscustomer(0).Enabled = False
            optreturnpartscustomer(1).Enabled = False
            treturncustomer.Enabled = False
            optreturnpartssc(0).Enabled = False
            optreturnpartssc(1).Enabled = False
            tnoscreturnparts.Enabled = False
            optreturnpartsparts(0).Enabled = False
            optreturnpartsparts(1).Enabled = False
            optreturnpartsparts(2).Enabled = False
            tpartnoreturnparts.Enabled = False
            tdescriptionreturnparts.Enabled = False
        Case 1:
            optreturnpartscustomer(0).Enabled = True
            optreturnpartscustomer(1).Enabled = True
            optreturnpartscustomer(0).Value = True
            treturncustomer.Enabled = False
            optreturnpartssc(0).Enabled = False
            optreturnpartssc(1).Enabled = False
            tnoscreturnparts.Enabled = False
            optreturnpartsparts(0).Enabled = False
            optreturnpartsparts(1).Enabled = False
            optreturnpartsparts(2).Enabled = False
            tpartnoreturnparts.Enabled = False
            tdescriptionreturnparts.Enabled = False
        Case 2:
            optreturnpartscustomer(0).Enabled = False
            optreturnpartscustomer(1).Enabled = False
            treturncustomer.Enabled = False
            optreturnpartssc(0).Enabled = True
            optreturnpartssc(1).Enabled = True
            optreturnpartssc(0).Value = True
            tnoscreturnparts.Enabled = False
            optreturnpartsparts(0).Enabled = False
            optreturnpartsparts(1).Enabled = False
            optreturnpartsparts(2).Enabled = False
            tpartnoreturnparts.Enabled = False
            tdescriptionreturnparts.Enabled = False
        Case 3:
            optreturnpartscustomer(0).Enabled = False
            optreturnpartscustomer(1).Enabled = False
            treturncustomer.Enabled = False
            optreturnpartssc(0).Enabled = False
            optreturnpartssc(1).Enabled = False
            tnoscreturnparts.Enabled = False
            optreturnpartsparts(0).Enabled = True
            optreturnpartsparts(1).Enabled = True
            optreturnpartsparts(2).Enabled = True
            optreturnpartsparts(0).Value = True
            tpartnoreturnparts.Enabled = False
            tdescriptionreturnparts.Enabled = False
    End Select
End Sub

Private Sub optreturnpartscustomer_Click(Index As Integer)
        Select Case Index
        Case 0:
            treturncustomer.Enabled = False
        Case 1:
            treturncustomer.Enabled = True
    End Select
End Sub

Private Sub optreturnpartspartnumber_Click(Index As Integer)
    Select Case Index
        Case 0:
            tpartnoreturnparts.Enabled = False
            tdescriptionreturnparts.Enabled = False
        Case 1:
            tpartnoreturnparts.Enabled = True
            tdescriptionreturnparts.Enabled = False
        Case 2:
            tpartnoreturnparts.Enabled = False
            tdescriptionreturnparts.Enabled = True
    End Select
End Sub

Private Sub optreturnpartsparts_Click(Index As Integer)
    Select Case Index
        Case 0:
            tpartnoreturnparts.Enabled = False
            tdescriptionreturnparts.Enabled = False
        Case 1:
            tpartnoreturnparts.Enabled = True
            tdescriptionreturnparts.Enabled = False
        Case 2:
            tpartnoreturnparts.Enabled = False
            tdescriptionreturnparts.Enabled = True
    End Select
End Sub

Private Sub optreturnpartssc_Click(Index As Integer)
    Select Case Index
        Case 0:
            tnoscreturnparts.Enabled = False
        Case 1:
            tnoscreturnparts.Enabled = True
    End Select
End Sub
