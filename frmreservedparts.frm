VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form frmreservedparts 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - RESERVED PARTS"
   ClientHeight    =   7935
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10935
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7935
   ScaleWidth      =   10935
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
      Height          =   405
      Left            =   0
      MaxLength       =   10
      TabIndex        =   31
      Top             =   480
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.Frame fnew 
      BackColor       =   &H00FFFFFF&
      Caption         =   "NEW RESERVE DATA"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6015
      Left            =   240
      TabIndex        =   15
      Top             =   1680
      Width           =   10455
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
         Left            =   2520
         MaxLength       =   2
         TabIndex        =   9
         Top             =   4320
         Width           =   495
      End
      Begin MSAdodcLib.Adodc adoparts 
         Height          =   330
         Left            =   240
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
      Begin VB.TextBox txtnoreservation 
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
         Left            =   2520
         MaxLength       =   12
         TabIndex        =   2
         Top             =   480
         Width           =   1935
      End
      Begin VB.CommandButton cmddelete 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Delete Reservation Data"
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
         Left            =   6960
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   4920
         Width           =   3255
      End
      Begin VB.CommandButton cmdedit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Edit Reservation Data"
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
         Left            =   3600
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   4920
         Width           =   3255
      End
      Begin VB.TextBox txtinputby 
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
         Left            =   2520
         MaxLength       =   50
         TabIndex        =   8
         Top             =   3840
         Width           =   7695
      End
      Begin VB.TextBox txtforcustomer 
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
         Left            =   2520
         MaxLength       =   50
         TabIndex        =   7
         Top             =   3360
         Width           =   7695
      End
      Begin VB.TextBox txtqtyreserved 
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
         Left            =   2520
         MaxLength       =   10
         TabIndex        =   6
         Top             =   2880
         Width           =   1695
      End
      Begin VB.TextBox txtdescription 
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
         Height          =   885
         Left            =   2520
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   5
         Top             =   1920
         Width           =   7695
      End
      Begin VB.TextBox txtpartno 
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
         Left            =   2520
         MaxLength       =   10
         TabIndex        =   4
         Top             =   1440
         Width           =   1695
      End
      Begin VB.CommandButton cmdnew 
         BackColor       =   &H00FFFFFF&
         Caption         =   "New Reservation Data"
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
         Top             =   4920
         Width           =   3255
      End
      Begin VB.TextBox txtreservedby 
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
         Left            =   2520
         MaxLength       =   50
         TabIndex        =   3
         Top             =   960
         Width           =   7695
      End
      Begin MSAdodcLib.Adodc adoproc 
         Height          =   375
         Left            =   0
         Top             =   5640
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
      Begin VB.Label Label19 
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
         Left            =   240
         TabIndex        =   33
         Top             =   4320
         Width           =   1815
      End
      Begin VB.Label Label18 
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
         Left            =   2400
         TabIndex        =   32
         Top             =   4320
         Width           =   135
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "No Reservation"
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
         TabIndex        =   30
         Top             =   480
         Width           =   1815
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
         Left            =   2400
         TabIndex        =   29
         Top             =   480
         Width           =   135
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
         Height          =   255
         Left            =   2400
         TabIndex        =   27
         Top             =   3840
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
         Height          =   255
         Left            =   240
         TabIndex        =   26
         Top             =   3840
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
         Height          =   255
         Left            =   2400
         TabIndex        =   25
         Top             =   3360
         Width           =   135
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "For Customer"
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
         TabIndex        =   24
         Top             =   3360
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
         Height          =   255
         Left            =   2400
         TabIndex        =   23
         Top             =   2880
         Width           =   135
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Qty Reserved"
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
         TabIndex        =   22
         Top             =   2880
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
         Height          =   255
         Left            =   2400
         TabIndex        =   21
         Top             =   1920
         Width           =   135
      End
      Begin VB.Label Label8 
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
         Height          =   255
         Left            =   240
         TabIndex        =   20
         Top             =   1920
         Width           =   1815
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
         Left            =   2400
         TabIndex        =   19
         Top             =   1440
         Width           =   135
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Part No"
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
         TabIndex        =   18
         Top             =   1440
         Width           =   1815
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
         Left            =   2400
         TabIndex        =   17
         Top             =   960
         Width           =   135
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Reserved By"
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
         TabIndex        =   16
         Top             =   960
         Width           =   1815
      End
   End
   Begin VB.OptionButton optreserve 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Browse Reserve Data"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   1
      Left            =   3120
      TabIndex        =   1
      Top             =   1200
      Width           =   2895
   End
   Begin VB.OptionButton optreserve 
      BackColor       =   &H00FFFFFF&
      Caption         =   "New Reserve Data"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   1200
      Width           =   2535
   End
   Begin MSAdodcLib.Adodc adouser 
      Height          =   330
      Left            =   480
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
      Left            =   0
      MaxLength       =   5
      TabIndex        =   13
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSAdodcLib.Adodc adoreserve 
      Height          =   375
      Left            =   9480
      Top             =   840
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
   Begin VB.Frame fbrowse 
      BackColor       =   &H00FFFFFF&
      Caption         =   "BROWSE RESERVE DATA"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6015
      Left            =   240
      TabIndex        =   28
      Top             =   1680
      Visible         =   0   'False
      Width           =   10455
      Begin MSAdodcLib.Adodc adosearch 
         Height          =   330
         Left            =   120
         Top             =   5520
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
      Begin VB.TextBox txtsearchinputby 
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
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   45
         Top             =   1080
         Visible         =   0   'False
         Width           =   7695
      End
      Begin VB.TextBox txtsearchcust 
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
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   44
         Top             =   1080
         Visible         =   0   'False
         Width           =   7695
      End
      Begin VB.TextBox txtsearchdesc 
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
         Left            =   1680
         MaxLength       =   100
         TabIndex        =   43
         Top             =   1080
         Visible         =   0   'False
         Width           =   8655
      End
      Begin VB.TextBox txtsearchreservedby 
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
         Left            =   1680
         MaxLength       =   50
         TabIndex        =   42
         Top             =   1080
         Visible         =   0   'False
         Width           =   7695
      End
      Begin VB.OptionButton optsearch 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Parts Description"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   2
         Left            =   6240
         TabIndex        =   41
         Top             =   360
         Width           =   2415
      End
      Begin VB.OptionButton optsearch 
         BackColor       =   &H00FFFFFF&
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
         Height          =   285
         Index           =   3
         Left            =   1680
         TabIndex        =   40
         Top             =   720
         Width           =   2175
      End
      Begin VB.OptionButton optsearch 
         BackColor       =   &H00FFFFFF&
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
         Height          =   285
         Index           =   4
         Left            =   4080
         TabIndex        =   39
         Top             =   720
         Width           =   2535
      End
      Begin VB.OptionButton optsearch 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Reserved By"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   1
         Left            =   4080
         TabIndex        =   38
         Top             =   360
         Width           =   1935
      End
      Begin VB.TextBox txtsearchno 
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
         Left            =   1680
         MaxLength       =   12
         TabIndex        =   36
         Top             =   1080
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.OptionButton optsearch 
         BackColor       =   &H00FFFFFF&
         Caption         =   "No Reservation"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   1680
         TabIndex        =   35
         Top             =   360
         Width           =   2175
      End
      Begin MSDataGridLib.DataGrid dgsearch 
         Bindings        =   "frmreservedparts.frx":0000
         Height          =   4335
         Left            =   120
         TabIndex        =   34
         Top             =   1560
         Width           =   10215
         _ExtentX        =   18018
         _ExtentY        =   7646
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
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Search By :"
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
         Left            =   120
         TabIndex        =   37
         Top             =   360
         Width           =   1455
      End
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "RESERVED PARTS"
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
      TabIndex        =   14
      Top             =   120
      Width           =   10455
   End
   Begin VB.Line Line1 
      BorderWidth     =   5
      X1              =   240
      X2              =   10680
      Y1              =   960
      Y2              =   960
   End
End
Attribute VB_Name = "frmreservedparts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command3_Click()
    adoreserve.Refresh
    adoreserve.Recordset.AddNew
End Sub

Private Sub dgreserve_AfterColEdit(ByVal ColIndex As Integer)
    If dgreserve.Col = 0 Then
        If dgreserve.Columns(0).Value = "" Then
            MsgBox "Should fill in Reserve By column!", vbOKOnly, "Error"
            Else
                dgreserve.Col = 1
        End If
                ElseIf dgreserve.Col = 1 Then
                adoproc.RecordSource = "select func_description('" & dgreserve.Columns(1) & "')"
                adoproc.Refresh
                dgreserve.Columns(2) = adoproc.Recordset.Fields(0).Value
                If Not dgreserve.Columns(2) = "Parts Unknown" Then
                    dgtempbookin.Col = 3
                    dgtempbookin.Col = 4
                End If
    End If
End Sub

Private Sub dgreserve_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If dgreserve.Col = 4 Then
        dgreserve.Columns(5).Value = txtuser.Text
        adoreserve.Recordset.AddNew
        dgreserve.Col = 0
    End If
    End If
End Sub

Private Sub cmddelete_Click()
    If cmddelete.Caption = "Delete Reservation Data" Then
        txtnoreservation.Text = ""
        txtnoreservation.SetFocus
        txtreservedby.Enabled = False
        txtpartno.Enabled = False
        txtqtyreserved.Enabled = False
        txtforcustomer.Enabled = False
        txtinputby.Enabled = False
        cmdnew.Enabled = False
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = True
        cmddelete.Caption = "Delete"
        ElseIf cmddelete.Caption = "Delete" Then
            adoproc.RecordSource = "call proc_delete_reservation('" & txtnoreservation.Text & "')"
            adoproc.Refresh
            MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Delete Reservation Data"
            txtnoreservation.Text = ""
            txtnoreservation.SetFocus
            txtreservedby.Enabled = False
            txtpartno.Enabled = False
            txtdescription.Enabled = False
            txtqtyreserved.Enabled = False
            txtforcustomer.Enabled = False
            txtinputby.Enabled = False
            cmdnew.Enabled = True
            cmdedit.Caption = "Edit Reservation Data"
            cmddelete.Enabled = True
            cmddelete.Caption = "Delete Reservation Data"
    End If
End Sub

Private Sub cmdedit_Click()
    If cmdedit.Caption = "Edit Reservation Data" Then
        txtnoreservation.Text = ""
        txtnoreservation.SetFocus
        txtreservedby.Enabled = True
        txtpartno.Enabled = True
        txtqtyreserved.Enabled = True
        txtforcustomer.Enabled = True
        txtinputby.Enabled = True
        cmdnew.Enabled = True
        cmdnew.Caption = "Update"
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        ElseIf cmdedit.Caption = "Cancel" Then
            txtnoreservation.Enabled = True
            txtnoreservation.Text = ""
            txtnoreservation.SetFocus
            txtreservedby.Enabled = False
            txtpartno.Enabled = False
            txtqtyreserved.Enabled = False
            txtforcustomer.Enabled = False
            txtinputby.Enabled = False
            cmdnew.Enabled = True
            cmdnew.Caption = "New Reservation Data"
            cmdedit.Caption = "Edit Reservation Data"
            cmddelete.Enabled = True
            cmddelete.Caption = "Delete Reservation Data"
    End If
End Sub

Private Sub cmdnew_Click()
    If cmdnew.Caption = "New Reservation Data" Then
        adoproc.RecordSource = "call proc_new_no_reservation('" & txtkode.Text & "')"
        adoproc.Refresh
        txtnoreservation.Text = adoproc.Recordset.Fields(0).Value
        txtnoreservation.Enabled = False
        txtreservedby.Enabled = True
        txtreservedby.SetFocus
        txtpartno.Enabled = True
        txtqtyreserved.Enabled = True
        txtforcustomer.Enabled = True
        txtinputby.Enabled = True
        cmdnew.Caption = "Save"
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        ElseIf cmdnew.Caption = "Save" Then
            adoproc.RecordSource = "call proc_insert_reservation('" & txtnoreservation.Text & "', '" & txtreservedby.Text & "', '" & txtpartno.Text & "', '" & txtqtyreserved.Text & "', '" & txtforcustomer.Text & "', '" & txtinputby.Text & "', '" & txtuser.Text & "')"
            adoproc.Refresh
            MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert New Reservation Data"
            txtnoreservation.Enabled = True
            txtnoreservation.Text = ""
            txtnoreservation.SetFocus
            txtreservedby.Enabled = False
            txtpartno.Enabled = False
            txtqtyreserved.Enabled = False
            txtforcustomer.Enabled = False
            txtinputby.Enabled = False
            cmdnew.Caption = "New Reservation Data"
            cmdedit.Caption = "Edit Reservation Data"
            cmddelete.Enabled = True
            ElseIf cmdnew.Caption = "Update" Then
                adoproc.RecordSource = "call proc_update_reservation('" & txtnoreservation.Text & "', '" & txtreservedby.Text & "', '" & txtpartno.Text & "', '" & txtqtyreserved.Text & "', '" & txtforcustomer.Text & "', '" & txtinputby.Text & "', '" & txtuser.Text & "')"
                adoproc.Refresh
                MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Update Reservation Data"
                txtnoreservation.Enabled = True
                txtnoreservation.Text = ""
                txtnoreservation.SetFocus
                txtreservedby.Enabled = False
                txtpartno.Enabled = False
                txtqtyreserved.Enabled = False
                txtforcustomer.Enabled = False
                txtinputby.Enabled = False
                cmdnew.Caption = "New Reservation Data"
                cmdedit.Caption = "Edit Reservation Data"
                cmddelete.Enabled = True
    End If
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
        
    txtkode.Text = Format$(Date, "YYYYMMDD")
        
    adouser.ConnectionString = s
    adouser.CommandType = adCmdText
    adouser.RecordSource = "select initial from user where user_name = '" & Mid(frmmainmenu.Caption, 41, 5) & "'"
    adouser.Refresh
    txtuser.Text = adouser.Recordset.Fields(0).Value
    txtinitial.Text = txtuser.Text
    
    adoproc.ConnectionString = s
    adoproc.CommandType = adCmdText
    
    adosearch.ConnectionString = s
    adosearch.CommandType = adCmdText
    
    adoparts.ConnectionString = s
    adoparts.CommandType = adCmdText
    
    adoreserve.ConnectionString = s
    adoreserve.CommandType = adCmdText
    adoreserve.RecordSource = "select * from reservation"
    adoreserve.Refresh
    
    optreserve(0).Value = True
End Sub

Private Sub optreserve_Click(Index As Integer)
    Select Case Index
        Case 0:
            fnew.Visible = True
            fbrowse.Visible = False
        Case 1:
            fnew.Visible = False
            fbrowse.Visible = True
    End Select
End Sub

Private Sub optsearch_Click(Index As Integer)
    Select Case Index
        Case 0:
            txtsearchno.Visible = True
            txtsearchreservedby.Visible = False
            txtsearchdesc.Visible = False
            txtsearchcust.Visible = False
            txtsearchinputby.Visible = False
            adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where No_Reservation like '" & txtsearchno.Text & "'"
            adosearch.Refresh
        Case 1:
            txtsearchno.Visible = False
            txtsearchreservedby.Visible = True
            txtsearchdesc.Visible = False
            txtsearchcust.Visible = False
            txtsearchinputby.Visible = False
            adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where Reserved_By like '" & txtsearchreservedby.Text & "'"
            adosearch.Refresh
        Case 2:
            txtsearchno.Visible = False
            txtsearchreservedby.Visible = False
            txtsearchdesc.Visible = True
            txtsearchcust.Visible = False
            txtsearchinputby.Visible = False
            adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where Description like '" & txtsearchno.Text & "'"
            adosearch.Refresh
        Case 3:
            txtsearchno.Visible = False
            txtsearchreservedby.Visible = False
            txtsearchdesc.Visible = False
            txtsearchcust.Visible = True
            txtsearchinputby.Visible = False
            adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where For_Customer like '" & txtsearchcust.Text & "'"
            adosearch.Refresh
        Case 4:
            txtsearchno.Visible = False
            txtsearchreservedby.Visible = False
            txtsearchdesc.Visible = False
            txtsearchcust.Visible = False
            txtsearchinputby.Visible = True
            adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where Input_By like '" & txtsearchinputby.Text & "'"
            adosearch.Refresh
    End Select
End Sub

Private Sub txtdescription_GotFocus()
    txtdescription.BackColor = &HC0FFFF
End Sub

Private Sub txtdescription_LostFocus()
    txtdescription.BackColor = &HFFFFFF
End Sub

Private Sub txtforcustomer_GotFocus()
    txtforcustomer.BackColor = &HC0FFFF
End Sub

Private Sub txtforcustomer_LostFocus()
    txtforcustomer.BackColor = &HFFFFFF
End Sub

Private Sub txtinputby_GotFocus()
    txtinputby.BackColor = &HC0FFFF
End Sub

Private Sub txtinputby_LostFocus()
    txtinputby.BackColor = &HFFFFFF
End Sub

Private Sub txtnoreservation_Change()
    adoproc.RecordSource = "select * from reservation where no_reservation = '" & txtnoreservation.Text & "'"
    adoproc.Refresh
    If Not adoproc.Recordset.EOF Then
        txtreservedby.Text = adoproc.Recordset.Fields(1).Value
        txtpartno.Text = adoproc.Recordset.Fields(2).Value
        txtqtyreserved.Text = adoproc.Recordset.Fields(3).Value
        txtforcustomer.Text = adoproc.Recordset.Fields(4).Value
        txtinputby.Text = adoproc.Recordset.Fields(5).Value
        txtinitial.Text = adoproc.Recordset.Fields(6).Value
        Else
            txtreservedby.Text = ""
            txtpartno.Text = ""
            txtqtyreserved.Text = ""
            txtforcustomer.Text = ""
            txtinputby.Text = ""
            txtinitial.Text = ""
    End If
End Sub

Private Sub txtnoreservation_GotFocus()
    txtnoreservation.BackColor = &HC0FFFF
End Sub


Private Sub txtnoreservation_LostFocus()
    txtnoreservation.BackColor = &HFFFFFF
End Sub

Private Sub txtpartno_Change()
    adoparts.RecordSource = "select description from parts where part_no = '" & txtpartno.Text & "'"
    adoparts.Refresh
    If Not adoparts.Recordset.EOF Then
        txtdescription.Text = adoparts.Recordset.Fields(0).Value
        Else
            txtdescription.Text = ""
    End If
End Sub

Private Sub txtpartno_GotFocus()
    txtpartno.BackColor = &HC0FFFF
End Sub

Private Sub txtpartno_LostFocus()
    txtpartno.BackColor = &HFFFFFF
End Sub

Private Sub txtqtyreserved_GotFocus()
    txtqtyreserved.BackColor = &HC0FFFF
End Sub

Private Sub txtqtyreserved_LostFocus()
    txtqtyreserved.BackColor = &HFFFFFF
End Sub

Private Sub txtreservedby_GotFocus()
    txtreservedby.BackColor = &HC0FFFF
End Sub

Private Sub txtreservedby_LostFocus()
    txtreservedby.BackColor = &HFFFFFF
End Sub

Private Sub txtsearchreservedby_Change()
    adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where Reserved_By like '" & txtsearchreservedby.Text & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchcust_Change()
    adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where For_Customer like '" & txtsearchcust.Text & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchdesc_Change()
    adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where Description like '" & txtsearchdesc.Text & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchinputby_Change()
    adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where Input_By like '" & txtsearchinputby.Text & "'"
    adosearch.Refresh
End Sub

Private Sub txtsearchno_Change()
    adosearch.RecordSource = "select No_Reservation, Reserved_By, part_no as 'Part Number', description as 'Description', Qty_Reserved, For_Customer, Input_By, Initial from reservation inner join parts using(part_no) where No_Reservation like '" & txtsearchno.Text & "'"
    adosearch.Refresh
End Sub
