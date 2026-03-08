VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmparts 
   BackColor       =   &H00FFFFFF&
   Caption         =   "PT. EUROASIATIC JAYA BANDUNG - PARTS"
   ClientHeight    =   14655
   ClientLeft      =   195
   ClientTop       =   525
   ClientWidth     =   19080
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   14655
   ScaleWidth      =   19080
   WindowState     =   2  'Maximized
   Begin MSAdodcLib.Adodc adoupdate 
      Height          =   330
      Left            =   1680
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
   Begin VB.TextBox txtnoupdate 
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
      MaxLength       =   12
      TabIndex        =   136
      Top             =   0
      Visible         =   0   'False
      Width           =   1935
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
      Left            =   3240
      MaxLength       =   10
      TabIndex        =   135
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin MSAdodcLib.Adodc adouser 
      Height          =   330
      Left            =   480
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
      MaxLength       =   2
      TabIndex        =   134
      Top             =   360
      Visible         =   0   'False
      Width           =   495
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
      Left            =   1920
      MaxLength       =   8
      TabIndex        =   133
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
   End
   Begin TabDlg.SSTab tabparts 
      Height          =   12975
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   18645
      _ExtentX        =   32888
      _ExtentY        =   22886
      _Version        =   393216
      Tabs            =   2
      TabsPerRow      =   2
      TabHeight       =   706
      BackColor       =   16777215
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Parts Detail"
      TabPicture(0)   =   "frmparts.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label3"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label5"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label6"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label7"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label8"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label9"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label10"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label11"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label12"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label13"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label14"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label15"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Label16"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label17"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Label18"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Label19"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label20"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Label21"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Label22"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Label23"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Label69"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Label68"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Label67"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "Label66"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Label65"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "Label64"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "Label63"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "Label62"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "Label61"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "Label59"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "Label58"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "Label57"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "Label56"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "Label55"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "Line6"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "Line5"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "Line4"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "lbltot(4)"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "lbltot(3)"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "lbltot(2)"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).Control(42)=   "lbltot(1)"
      Tab(0).Control(42).Enabled=   0   'False
      Tab(0).Control(43)=   "lbltot(0)"
      Tab(0).Control(43).Enabled=   0   'False
      Tab(0).Control(44)=   "Line3"
      Tab(0).Control(44).Enabled=   0   'False
      Tab(0).Control(45)=   "Label53"
      Tab(0).Control(45).Enabled=   0   'False
      Tab(0).Control(46)=   "Label52"
      Tab(0).Control(46).Enabled=   0   'False
      Tab(0).Control(47)=   "Label51"
      Tab(0).Control(47).Enabled=   0   'False
      Tab(0).Control(48)=   "Label50"
      Tab(0).Control(48).Enabled=   0   'False
      Tab(0).Control(49)=   "Label49"
      Tab(0).Control(49).Enabled=   0   'False
      Tab(0).Control(50)=   "Label48"
      Tab(0).Control(50).Enabled=   0   'False
      Tab(0).Control(51)=   "Label47"
      Tab(0).Control(51).Enabled=   0   'False
      Tab(0).Control(52)=   "Label46"
      Tab(0).Control(52).Enabled=   0   'False
      Tab(0).Control(53)=   "Label45"
      Tab(0).Control(53).Enabled=   0   'False
      Tab(0).Control(54)=   "Label44"
      Tab(0).Control(54).Enabled=   0   'False
      Tab(0).Control(55)=   "Label43"
      Tab(0).Control(55).Enabled=   0   'False
      Tab(0).Control(56)=   "Label42"
      Tab(0).Control(56).Enabled=   0   'False
      Tab(0).Control(57)=   "Label28"
      Tab(0).Control(57).Enabled=   0   'False
      Tab(0).Control(58)=   "Label25"
      Tab(0).Control(58).Enabled=   0   'False
      Tab(0).Control(59)=   "Label41"
      Tab(0).Control(59).Enabled=   0   'False
      Tab(0).Control(60)=   "Label40"
      Tab(0).Control(60).Enabled=   0   'False
      Tab(0).Control(61)=   "Label39"
      Tab(0).Control(61).Enabled=   0   'False
      Tab(0).Control(62)=   "Label38"
      Tab(0).Control(62).Enabled=   0   'False
      Tab(0).Control(63)=   "Label37"
      Tab(0).Control(63).Enabled=   0   'False
      Tab(0).Control(64)=   "Label36"
      Tab(0).Control(64).Enabled=   0   'False
      Tab(0).Control(65)=   "Label35"
      Tab(0).Control(65).Enabled=   0   'False
      Tab(0).Control(66)=   "Label34"
      Tab(0).Control(66).Enabled=   0   'False
      Tab(0).Control(67)=   "Label33"
      Tab(0).Control(67).Enabled=   0   'False
      Tab(0).Control(68)=   "Label32"
      Tab(0).Control(68).Enabled=   0   'False
      Tab(0).Control(69)=   "Label31"
      Tab(0).Control(69).Enabled=   0   'False
      Tab(0).Control(70)=   "Label30"
      Tab(0).Control(70).Enabled=   0   'False
      Tab(0).Control(71)=   "Label29"
      Tab(0).Control(71).Enabled=   0   'False
      Tab(0).Control(72)=   "Line2"
      Tab(0).Control(72).Enabled=   0   'False
      Tab(0).Control(73)=   "Label27"
      Tab(0).Control(73).Enabled=   0   'False
      Tab(0).Control(74)=   "Label26"
      Tab(0).Control(74).Enabled=   0   'False
      Tab(0).Control(75)=   "Line7"
      Tab(0).Control(75).Enabled=   0   'False
      Tab(0).Control(76)=   "Label60"
      Tab(0).Control(76).Enabled=   0   'False
      Tab(0).Control(77)=   "ado4last"
      Tab(0).Control(77).Enabled=   0   'False
      Tab(0).Control(78)=   "ador2"
      Tab(0).Control(78).Enabled=   0   'False
      Tab(0).Control(79)=   "ador3"
      Tab(0).Control(79).Enabled=   0   'False
      Tab(0).Control(80)=   "ador4"
      Tab(0).Control(80).Enabled=   0   'False
      Tab(0).Control(81)=   "ador5"
      Tab(0).Control(81).Enabled=   0   'False
      Tab(0).Control(82)=   "ador6"
      Tab(0).Control(82).Enabled=   0   'False
      Tab(0).Control(83)=   "ador7"
      Tab(0).Control(83).Enabled=   0   'False
      Tab(0).Control(84)=   "ador8"
      Tab(0).Control(84).Enabled=   0   'False
      Tab(0).Control(85)=   "ador9"
      Tab(0).Control(85).Enabled=   0   'False
      Tab(0).Control(86)=   "ador10"
      Tab(0).Control(86).Enabled=   0   'False
      Tab(0).Control(87)=   "ador11"
      Tab(0).Control(87).Enabled=   0   'False
      Tab(0).Control(88)=   "ador12"
      Tab(0).Control(88).Enabled=   0   'False
      Tab(0).Control(89)=   "ador1"
      Tab(0).Control(89).Enabled=   0   'False
      Tab(0).Control(90)=   "adoo2"
      Tab(0).Control(90).Enabled=   0   'False
      Tab(0).Control(91)=   "adoo3"
      Tab(0).Control(91).Enabled=   0   'False
      Tab(0).Control(92)=   "adoo4"
      Tab(0).Control(92).Enabled=   0   'False
      Tab(0).Control(93)=   "adoo5"
      Tab(0).Control(93).Enabled=   0   'False
      Tab(0).Control(94)=   "adoo6"
      Tab(0).Control(94).Enabled=   0   'False
      Tab(0).Control(95)=   "adoo7"
      Tab(0).Control(95).Enabled=   0   'False
      Tab(0).Control(96)=   "adoo8"
      Tab(0).Control(96).Enabled=   0   'False
      Tab(0).Control(97)=   "adoo9"
      Tab(0).Control(97).Enabled=   0   'False
      Tab(0).Control(98)=   "adoo10"
      Tab(0).Control(98).Enabled=   0   'False
      Tab(0).Control(99)=   "adoo11"
      Tab(0).Control(99).Enabled=   0   'False
      Tab(0).Control(100)=   "adoo12"
      Tab(0).Control(100).Enabled=   0   'False
      Tab(0).Control(101)=   "adoo1"
      Tab(0).Control(101).Enabled=   0   'False
      Tab(0).Control(102)=   "adoi4"
      Tab(0).Control(102).Enabled=   0   'False
      Tab(0).Control(103)=   "adoi5"
      Tab(0).Control(103).Enabled=   0   'False
      Tab(0).Control(104)=   "adoi6"
      Tab(0).Control(104).Enabled=   0   'False
      Tab(0).Control(105)=   "adoi7"
      Tab(0).Control(105).Enabled=   0   'False
      Tab(0).Control(106)=   "adoi8"
      Tab(0).Control(106).Enabled=   0   'False
      Tab(0).Control(107)=   "adoi9"
      Tab(0).Control(107).Enabled=   0   'False
      Tab(0).Control(108)=   "adoi10"
      Tab(0).Control(108).Enabled=   0   'False
      Tab(0).Control(109)=   "adoi11"
      Tab(0).Control(109).Enabled=   0   'False
      Tab(0).Control(110)=   "adoi3"
      Tab(0).Control(110).Enabled=   0   'False
      Tab(0).Control(111)=   "adoi12"
      Tab(0).Control(111).Enabled=   0   'False
      Tab(0).Control(112)=   "adoi2"
      Tab(0).Control(112).Enabled=   0   'False
      Tab(0).Control(113)=   "optyear(0)"
      Tab(0).Control(113).Enabled=   0   'False
      Tab(0).Control(114)=   "optyear(1)"
      Tab(0).Control(114).Enabled=   0   'False
      Tab(0).Control(115)=   "optyear(2)"
      Tab(0).Control(115).Enabled=   0   'False
      Tab(0).Control(116)=   "optyear(3)"
      Tab(0).Control(116).Enabled=   0   'False
      Tab(0).Control(117)=   "optyear(4)"
      Tab(0).Control(117).Enabled=   0   'False
      Tab(0).Control(118)=   "optyear(5)"
      Tab(0).Control(118).Enabled=   0   'False
      Tab(0).Control(119)=   "dgtransaksi"
      Tab(0).Control(119).Enabled=   0   'False
      Tab(0).Control(120)=   "adotransaction"
      Tab(0).Control(120).Enabled=   0   'False
      Tab(0).Control(121)=   "adoproc"
      Tab(0).Control(121).Enabled=   0   'False
      Tab(0).Control(122)=   "txtinput"
      Tab(0).Control(122).Enabled=   0   'False
      Tab(0).Control(123)=   "txtremark"
      Tab(0).Control(123).Enabled=   0   'False
      Tab(0).Control(124)=   "txtstock"
      Tab(0).Control(124).Enabled=   0   'False
      Tab(0).Control(125)=   "txtminstock"
      Tab(0).Control(125).Enabled=   0   'False
      Tab(0).Control(126)=   "txtenginetype"
      Tab(0).Control(126).Enabled=   0   'False
      Tab(0).Control(127)=   "txtlocation"
      Tab(0).Control(127).Enabled=   0   'False
      Tab(0).Control(128)=   "txtmanufacturer"
      Tab(0).Control(128).Enabled=   0   'False
      Tab(0).Control(129)=   "txttype"
      Tab(0).Control(129).Enabled=   0   'False
      Tab(0).Control(130)=   "txtdescription"
      Tab(0).Control(130).Enabled=   0   'False
      Tab(0).Control(131)=   "txtrespn"
      Tab(0).Control(131).Enabled=   0   'False
      Tab(0).Control(132)=   "txtpartno"
      Tab(0).Control(132).Enabled=   0   'False
      Tab(0).Control(133)=   "cmdnew"
      Tab(0).Control(133).Enabled=   0   'False
      Tab(0).Control(134)=   "cmdedit"
      Tab(0).Control(134).Enabled=   0   'False
      Tab(0).Control(135)=   "cmddelete"
      Tab(0).Control(135).Enabled=   0   'False
      Tab(0).Control(136)=   "adodetail"
      Tab(0).Control(136).Enabled=   0   'False
      Tab(0).Control(137)=   "txtr3"
      Tab(0).Control(137).Enabled=   0   'False
      Tab(0).Control(138)=   "txtr4"
      Tab(0).Control(138).Enabled=   0   'False
      Tab(0).Control(139)=   "txtr2"
      Tab(0).Control(139).Enabled=   0   'False
      Tab(0).Control(140)=   "txtr1"
      Tab(0).Control(140).Enabled=   0   'False
      Tab(0).Control(141)=   "txtr7"
      Tab(0).Control(141).Enabled=   0   'False
      Tab(0).Control(142)=   "txtr8"
      Tab(0).Control(142).Enabled=   0   'False
      Tab(0).Control(143)=   "txtr6"
      Tab(0).Control(143).Enabled=   0   'False
      Tab(0).Control(144)=   "txtr5"
      Tab(0).Control(144).Enabled=   0   'False
      Tab(0).Control(145)=   "txtr11"
      Tab(0).Control(145).Enabled=   0   'False
      Tab(0).Control(146)=   "txtr12"
      Tab(0).Control(146).Enabled=   0   'False
      Tab(0).Control(147)=   "txtr10"
      Tab(0).Control(147).Enabled=   0   'False
      Tab(0).Control(148)=   "txtr9"
      Tab(0).Control(148).Enabled=   0   'False
      Tab(0).Control(149)=   "txts4last"
      Tab(0).Control(149).Enabled=   0   'False
      Tab(0).Control(150)=   "txtsnow"
      Tab(0).Control(150).Enabled=   0   'False
      Tab(0).Control(151)=   "txtslast"
      Tab(0).Control(151).Enabled=   0   'False
      Tab(0).Control(152)=   "txts3last"
      Tab(0).Control(152).Enabled=   0   'False
      Tab(0).Control(153)=   "txts2last"
      Tab(0).Control(153).Enabled=   0   'False
      Tab(0).Control(154)=   "txto9"
      Tab(0).Control(154).Enabled=   0   'False
      Tab(0).Control(155)=   "txto10"
      Tab(0).Control(155).Enabled=   0   'False
      Tab(0).Control(156)=   "txto12"
      Tab(0).Control(156).Enabled=   0   'False
      Tab(0).Control(157)=   "txto11"
      Tab(0).Control(157).Enabled=   0   'False
      Tab(0).Control(158)=   "txto5"
      Tab(0).Control(158).Enabled=   0   'False
      Tab(0).Control(159)=   "txto6"
      Tab(0).Control(159).Enabled=   0   'False
      Tab(0).Control(160)=   "txto8"
      Tab(0).Control(160).Enabled=   0   'False
      Tab(0).Control(161)=   "txto7"
      Tab(0).Control(161).Enabled=   0   'False
      Tab(0).Control(162)=   "txto1"
      Tab(0).Control(162).Enabled=   0   'False
      Tab(0).Control(163)=   "txto2"
      Tab(0).Control(163).Enabled=   0   'False
      Tab(0).Control(164)=   "txto4"
      Tab(0).Control(164).Enabled=   0   'False
      Tab(0).Control(165)=   "txto3"
      Tab(0).Control(165).Enabled=   0   'False
      Tab(0).Control(166)=   "txti9"
      Tab(0).Control(166).Enabled=   0   'False
      Tab(0).Control(167)=   "txti10"
      Tab(0).Control(167).Enabled=   0   'False
      Tab(0).Control(168)=   "txti12"
      Tab(0).Control(168).Enabled=   0   'False
      Tab(0).Control(169)=   "txti11"
      Tab(0).Control(169).Enabled=   0   'False
      Tab(0).Control(170)=   "txti5"
      Tab(0).Control(170).Enabled=   0   'False
      Tab(0).Control(171)=   "txti6"
      Tab(0).Control(171).Enabled=   0   'False
      Tab(0).Control(172)=   "txti8"
      Tab(0).Control(172).Enabled=   0   'False
      Tab(0).Control(173)=   "txti7"
      Tab(0).Control(173).Enabled=   0   'False
      Tab(0).Control(174)=   "txti1"
      Tab(0).Control(174).Enabled=   0   'False
      Tab(0).Control(175)=   "txti2"
      Tab(0).Control(175).Enabled=   0   'False
      Tab(0).Control(176)=   "txti4"
      Tab(0).Control(176).Enabled=   0   'False
      Tab(0).Control(177)=   "txti3"
      Tab(0).Control(177).Enabled=   0   'False
      Tab(0).Control(178)=   "adonow"
      Tab(0).Control(178).Enabled=   0   'False
      Tab(0).Control(179)=   "adolast"
      Tab(0).Control(179).Enabled=   0   'False
      Tab(0).Control(180)=   "ado2last"
      Tab(0).Control(180).Enabled=   0   'False
      Tab(0).Control(181)=   "ado3last"
      Tab(0).Control(181).Enabled=   0   'False
      Tab(0).Control(182)=   "adoi1"
      Tab(0).Control(182).Enabled=   0   'False
      Tab(0).Control(183)=   "Command1"
      Tab(0).Control(183).Enabled=   0   'False
      Tab(0).Control(184)=   "txtyear"
      Tab(0).Control(184).Enabled=   0   'False
      Tab(0).Control(185)=   "txtmonth"
      Tab(0).Control(185).Enabled=   0   'False
      Tab(0).Control(186)=   "Frame1"
      Tab(0).Control(186).Enabled=   0   'False
      Tab(0).ControlCount=   187
      TabCaption(1)   =   "Search Parts"
      TabPicture(1)   =   "frmparts.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "lblpartno"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).Control(1)=   "lblrespn"
      Tab(1).Control(1).Enabled=   0   'False
      Tab(1).Control(2)=   "lbldescription"
      Tab(1).Control(2).Enabled=   0   'False
      Tab(1).Control(3)=   "lbltype"
      Tab(1).Control(3).Enabled=   0   'False
      Tab(1).Control(4)=   "lblmanufacturer"
      Tab(1).Control(4).Enabled=   0   'False
      Tab(1).Control(5)=   "lbllocation"
      Tab(1).Control(5).Enabled=   0   'False
      Tab(1).Control(6)=   "lblenginetype"
      Tab(1).Control(6).Enabled=   0   'False
      Tab(1).Control(7)=   "lblminstock"
      Tab(1).Control(7).Enabled=   0   'False
      Tab(1).Control(8)=   "lblstock"
      Tab(1).Control(8).Enabled=   0   'False
      Tab(1).Control(9)=   "lblremark"
      Tab(1).Control(9).Enabled=   0   'False
      Tab(1).Control(10)=   "lblmark"
      Tab(1).Control(10).Enabled=   0   'False
      Tab(1).Control(11)=   "Label24"
      Tab(1).Control(11).Enabled=   0   'False
      Tab(1).Control(12)=   "txtremarkdata"
      Tab(1).Control(12).Enabled=   0   'False
      Tab(1).Control(13)=   "txtstockdata"
      Tab(1).Control(13).Enabled=   0   'False
      Tab(1).Control(14)=   "txtminstockdata"
      Tab(1).Control(14).Enabled=   0   'False
      Tab(1).Control(15)=   "txtenginetypedata"
      Tab(1).Control(15).Enabled=   0   'False
      Tab(1).Control(16)=   "txtlocationdata"
      Tab(1).Control(16).Enabled=   0   'False
      Tab(1).Control(17)=   "txtmanufacturerdata"
      Tab(1).Control(17).Enabled=   0   'False
      Tab(1).Control(18)=   "txttypedata"
      Tab(1).Control(18).Enabled=   0   'False
      Tab(1).Control(19)=   "txtrespndata"
      Tab(1).Control(19).Enabled=   0   'False
      Tab(1).Control(20)=   "txtpartnodata"
      Tab(1).Control(20).Enabled=   0   'False
      Tab(1).Control(21)=   "optparts(0)"
      Tab(1).Control(21).Enabled=   0   'False
      Tab(1).Control(22)=   "optparts(1)"
      Tab(1).Control(22).Enabled=   0   'False
      Tab(1).Control(23)=   "optparts(2)"
      Tab(1).Control(23).Enabled=   0   'False
      Tab(1).Control(24)=   "optparts(3)"
      Tab(1).Control(24).Enabled=   0   'False
      Tab(1).Control(25)=   "optparts(4)"
      Tab(1).Control(25).Enabled=   0   'False
      Tab(1).Control(26)=   "optparts(5)"
      Tab(1).Control(26).Enabled=   0   'False
      Tab(1).Control(27)=   "optparts(6)"
      Tab(1).Control(27).Enabled=   0   'False
      Tab(1).Control(28)=   "optparts(7)"
      Tab(1).Control(28).Enabled=   0   'False
      Tab(1).Control(29)=   "optparts(8)"
      Tab(1).Control(29).Enabled=   0   'False
      Tab(1).Control(30)=   "optparts(9)"
      Tab(1).Control(30).Enabled=   0   'False
      Tab(1).Control(31)=   "dgparts"
      Tab(1).Control(31).Enabled=   0   'False
      Tab(1).Control(32)=   "adoparts"
      Tab(1).Control(32).Enabled=   0   'False
      Tab(1).Control(33)=   "txtdescriptiondata"
      Tab(1).Control(33).Enabled=   0   'False
      Tab(1).ControlCount=   34
      Begin VB.Frame Frame1 
         Caption         =   "Select Month :"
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
         Left            =   120
         TabIndex        =   188
         Top             =   4680
         Width           =   12855
         Begin VB.OptionButton optmonth 
            Caption         =   "All"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   0
            Left            =   240
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   22
            Top             =   360
            Value           =   -1  'True
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Jan"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   1
            Left            =   1200
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   23
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Feb"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   2
            Left            =   2160
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   24
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Mar"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   3
            Left            =   3120
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   25
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Apr"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   4
            Left            =   4080
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   26
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "May"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   5
            Left            =   5040
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   27
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Jun"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   6
            Left            =   6000
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   28
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Jul"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   7
            Left            =   6960
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   29
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Agt"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   8
            Left            =   7920
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   30
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Sep"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   9
            Left            =   8880
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   31
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Oct"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   10
            Left            =   9840
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   32
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Nov"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   11
            Left            =   10800
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   33
            Top             =   360
            Width           =   765
         End
         Begin VB.OptionButton optmonth 
            Caption         =   "Dec"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   270
            Index           =   12
            Left            =   11760
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   34
            Top             =   360
            Width           =   765
         End
      End
      Begin VB.TextBox txtmonth 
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
         MaxLength       =   2
         TabIndex        =   187
         Top             =   7920
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.TextBox txtyear 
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
         MaxLength       =   4
         TabIndex        =   186
         Top             =   8280
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.TextBox txtdescriptiondata 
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
         Left            =   -73320
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   87
         Top             =   1560
         Visible         =   0   'False
         Width           =   16695
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "See Updated Parts"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1365
         Left            =   13080
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   3480
         Width           =   5295
      End
      Begin MSAdodcLib.Adodc adoi1 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ado3last 
         Height          =   330
         Left            =   13080
         Top             =   5760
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
         Caption         =   "Adodc4"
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
      Begin MSAdodcLib.Adodc ado2last 
         Height          =   330
         Left            =   13080
         Top             =   5760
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
         Caption         =   "Adodc3"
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
      Begin MSAdodcLib.Adodc adolast 
         Height          =   330
         Left            =   13080
         Top             =   5760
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
      Begin MSAdodcLib.Adodc adonow 
         Height          =   330
         Left            =   13080
         Top             =   5760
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
      Begin VB.TextBox txti3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi3"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   43
         Top             =   8040
         Width           =   1095
      End
      Begin VB.TextBox txti4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi4"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   44
         Top             =   8520
         Width           =   1095
      End
      Begin VB.TextBox txti2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi2"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   42
         Top             =   7560
         Width           =   1095
      End
      Begin VB.TextBox txti1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi1"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   41
         Top             =   7080
         Width           =   1095
      End
      Begin VB.TextBox txti7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi7"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   47
         Top             =   9960
         Width           =   1095
      End
      Begin VB.TextBox txti8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi8"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   48
         Top             =   10440
         Width           =   1095
      End
      Begin VB.TextBox txti6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi6"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   46
         Top             =   9480
         Width           =   1095
      End
      Begin VB.TextBox txti5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi5"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   45
         Top             =   9000
         Width           =   1095
      End
      Begin VB.TextBox txti11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi11"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   51
         Top             =   11880
         Width           =   1095
      End
      Begin VB.TextBox txti12 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi12"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   52
         Top             =   12360
         Width           =   1095
      End
      Begin VB.TextBox txti10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi10"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   50
         Top             =   11400
         Width           =   1095
      End
      Begin VB.TextBox txti9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "in"
         DataSource      =   "adoi9"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   49
         Top             =   10920
         Width           =   1095
      End
      Begin VB.TextBox txto3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo3"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   55
         Top             =   8040
         Width           =   1095
      End
      Begin VB.TextBox txto4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo4"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   56
         Top             =   8520
         Width           =   1095
      End
      Begin VB.TextBox txto2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo2"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   54
         Top             =   7560
         Width           =   1095
      End
      Begin VB.TextBox txto1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo1"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   53
         Top             =   7080
         Width           =   1095
      End
      Begin VB.TextBox txto7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo7"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   59
         Top             =   9960
         Width           =   1095
      End
      Begin VB.TextBox txto8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo8"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   60
         Top             =   10440
         Width           =   1095
      End
      Begin VB.TextBox txto6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo6"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   58
         Top             =   9480
         Width           =   1095
      End
      Begin VB.TextBox txto5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo5"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   57
         Top             =   9000
         Width           =   1095
      End
      Begin VB.TextBox txto11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo11"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   63
         Top             =   11880
         Width           =   1095
      End
      Begin VB.TextBox txto12 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo12"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   64
         Top             =   12360
         Width           =   1095
      End
      Begin VB.TextBox txto10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo10"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   62
         Top             =   11400
         Width           =   1095
      End
      Begin VB.TextBox txto9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "out"
         DataSource      =   "adoo9"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   61
         Top             =   10920
         Width           =   1095
      End
      Begin VB.TextBox txts2last 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "total"
         DataSource      =   "ado2last"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   38
         Top             =   5640
         Width           =   1095
      End
      Begin VB.TextBox txts3last 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "total"
         DataSource      =   "ado3last"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   39
         Top             =   5160
         Width           =   1095
      End
      Begin VB.TextBox txtslast 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "total"
         DataSource      =   "adolast"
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
         Left            =   15480
         MaxLength       =   10
         TabIndex        =   37
         Top             =   5160
         Width           =   1095
      End
      Begin VB.TextBox txtsnow 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "total"
         DataSource      =   "adonow"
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
         Left            =   13680
         MaxLength       =   10
         TabIndex        =   36
         Top             =   5640
         Width           =   1095
      End
      Begin VB.TextBox txts4last 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "total"
         DataSource      =   "ado4last"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   40
         Top             =   5640
         Width           =   1095
      End
      Begin VB.TextBox txtr9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador9"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   73
         Top             =   10920
         Width           =   1095
      End
      Begin VB.TextBox txtr10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador10"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   74
         Top             =   11400
         Width           =   1095
      End
      Begin VB.TextBox txtr12 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador12"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   76
         Top             =   12360
         Width           =   1095
      End
      Begin VB.TextBox txtr11 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador11"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   75
         Top             =   11880
         Width           =   1095
      End
      Begin VB.TextBox txtr5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador5"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   69
         Top             =   9000
         Width           =   1095
      End
      Begin VB.TextBox txtr6 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador6"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   70
         Top             =   9480
         Width           =   1095
      End
      Begin VB.TextBox txtr8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador8"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   72
         Top             =   10440
         Width           =   1095
      End
      Begin VB.TextBox txtr7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador7"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   71
         Top             =   9960
         Width           =   1095
      End
      Begin VB.TextBox txtr1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador1"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   65
         Top             =   7080
         Width           =   1095
      End
      Begin VB.TextBox txtr2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador2"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   66
         Top             =   7560
         Width           =   1095
      End
      Begin VB.TextBox txtr4 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador4"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   68
         Top             =   8520
         Width           =   1095
      End
      Begin VB.TextBox txtr3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         DataField       =   "return"
         DataSource      =   "ador3"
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
         Left            =   17280
         MaxLength       =   10
         TabIndex        =   67
         Top             =   8040
         Width           =   1095
      End
      Begin MSAdodcLib.Adodc adodetail 
         Height          =   330
         Left            =   0
         Top             =   8640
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
      Begin MSAdodcLib.Adodc adoparts 
         Height          =   330
         Left            =   -75000
         Top             =   4320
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
      Begin MSDataGridLib.DataGrid dgparts 
         Bindings        =   "frmparts.frx":0038
         Height          =   10575
         Left            =   -74760
         TabIndex        =   97
         Top             =   2160
         Width           =   18135
         _ExtentX        =   31988
         _ExtentY        =   18653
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
      Begin VB.OptionButton optparts 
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
         Height          =   375
         Index           =   9
         Left            =   -65640
         TabIndex        =   86
         Top             =   1080
         Width           =   1455
      End
      Begin VB.OptionButton optparts 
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
         Height          =   375
         Index           =   8
         Left            =   -67080
         TabIndex        =   85
         Top             =   1080
         Width           =   1455
      End
      Begin VB.OptionButton optparts 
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
         Index           =   7
         Left            =   -69000
         TabIndex        =   84
         Top             =   1080
         Width           =   1455
      End
      Begin VB.OptionButton optparts 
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
         Height          =   375
         Index           =   6
         Left            =   -71040
         TabIndex        =   83
         Top             =   1080
         Width           =   1815
      End
      Begin VB.OptionButton optparts 
         Caption         =   "Manufacturer"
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
         Index           =   5
         Left            =   -73320
         TabIndex        =   82
         Top             =   1080
         Width           =   1935
      End
      Begin VB.OptionButton optparts 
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
         Height          =   375
         Index           =   4
         Left            =   -65640
         TabIndex        =   81
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton optparts 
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
         Height          =   375
         Index           =   3
         Left            =   -67080
         TabIndex        =   80
         Top             =   600
         Width           =   975
      End
      Begin VB.OptionButton optparts 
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
         Height          =   375
         Index           =   2
         Left            =   -69000
         TabIndex        =   79
         Top             =   600
         Width           =   1815
      End
      Begin VB.OptionButton optparts 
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
         Height          =   375
         Index           =   1
         Left            =   -71040
         TabIndex        =   78
         Top             =   600
         Width           =   1335
      End
      Begin VB.OptionButton optparts 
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
         Height          =   375
         Index           =   0
         Left            =   -73320
         TabIndex        =   77
         Top             =   600
         Width           =   1215
      End
      Begin VB.TextBox txtpartnodata 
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
         Left            =   -73320
         MaxLength       =   10
         TabIndex        =   95
         Top             =   1560
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox txtrespndata 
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
         Left            =   -73320
         MaxLength       =   15
         TabIndex        =   94
         Top             =   1560
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox txttypedata 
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
         Left            =   -73320
         MaxLength       =   20
         TabIndex        =   91
         Top             =   1560
         Visible         =   0   'False
         Width           =   3135
      End
      Begin VB.TextBox txtmanufacturerdata 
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
         Left            =   -73320
         MaxLength       =   20
         TabIndex        =   90
         Top             =   1560
         Visible         =   0   'False
         Width           =   3135
      End
      Begin VB.TextBox txtlocationdata 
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
         Left            =   -73320
         MaxLength       =   20
         TabIndex        =   92
         Top             =   1560
         Visible         =   0   'False
         Width           =   3135
      End
      Begin VB.TextBox txtenginetypedata 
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
         Left            =   -73320
         MaxLength       =   20
         TabIndex        =   93
         Top             =   1560
         Visible         =   0   'False
         Width           =   3135
      End
      Begin VB.TextBox txtminstockdata 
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
         Left            =   -73320
         MaxLength       =   13
         TabIndex        =   96
         Top             =   1560
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.TextBox txtstockdata 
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
         Left            =   -73320
         MaxLength       =   13
         TabIndex        =   88
         Top             =   1560
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.TextBox txtremarkdata 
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
         Left            =   -73320
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   89
         Top             =   1560
         Visible         =   0   'False
         Width           =   16695
      End
      Begin VB.CommandButton cmddelete 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Delete Parts"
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
         Left            =   8760
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   3480
         Width           =   4095
      End
      Begin VB.CommandButton cmdedit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Edit Parts"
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
         Left            =   4440
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   3480
         Width           =   4215
      End
      Begin VB.CommandButton cmdnew 
         BackColor       =   &H00FFFFFF&
         Caption         =   "New Parts"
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
         TabIndex        =   12
         Top             =   3480
         Width           =   4095
      End
      Begin VB.TextBox txtpartno 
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
         Left            =   1680
         MaxLength       =   10
         TabIndex        =   1
         Top             =   720
         Width           =   1695
      End
      Begin VB.TextBox txtrespn 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   6120
         MaxLength       =   15
         TabIndex        =   2
         Top             =   720
         Width           =   2415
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
         ForeColor       =   &H00000000&
         Height          =   1335
         Left            =   1680
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   3
         Top             =   1200
         Width           =   6855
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   10200
         MaxLength       =   20
         TabIndex        =   4
         Top             =   1200
         Width           =   3135
      End
      Begin VB.TextBox txtmanufacturer 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   10200
         MaxLength       =   20
         TabIndex        =   5
         Top             =   1680
         Width           =   3135
      End
      Begin VB.TextBox txtlocation 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   15240
         MaxLength       =   20
         TabIndex        =   9
         Top             =   720
         Width           =   3135
      End
      Begin VB.TextBox txtenginetype 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   15240
         MaxLength       =   20
         TabIndex        =   10
         Top             =   1200
         Width           =   3135
      End
      Begin VB.TextBox txtminstock 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   10200
         MaxLength       =   13
         TabIndex        =   7
         Top             =   2160
         Width           =   2055
      End
      Begin VB.TextBox txtstock 
         BackColor       =   &H00FFFFFF&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   26.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   720
         Left            =   1680
         MaxLength       =   13
         TabIndex        =   6
         Top             =   2640
         Width           =   6855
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
         ForeColor       =   &H00000000&
         Height          =   1695
         Left            =   15240
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   11
         Top             =   1680
         Width           =   3135
      End
      Begin VB.TextBox txtinput 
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
         ForeColor       =   &H00000000&
         Height          =   390
         Left            =   10200
         MaxLength       =   2
         TabIndex        =   8
         Top             =   2640
         Width           =   495
      End
      Begin MSAdodcLib.Adodc adoproc 
         Height          =   330
         Left            =   0
         Top             =   9360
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
      Begin MSAdodcLib.Adodc adotransaction 
         Height          =   330
         Left            =   0
         Top             =   9000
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
      Begin MSDataGridLib.DataGrid dgtransaksi 
         Bindings        =   "frmparts.frx":004F
         Height          =   7215
         Left            =   120
         TabIndex        =   35
         Top             =   5640
         Width           =   12855
         _ExtentX        =   22675
         _ExtentY        =   12726
         _Version        =   393216
         BackColor       =   16777215
         Enabled         =   -1  'True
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
      Begin VB.OptionButton optyear 
         Caption         =   "4 Last Year"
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
         Index           =   5
         Left            =   7680
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   20
         Top             =   4320
         Width           =   975
      End
      Begin VB.OptionButton optyear 
         Caption         =   "3 Last Year"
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
         Index           =   4
         Left            =   6480
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   19
         Top             =   4320
         Width           =   1095
      End
      Begin VB.OptionButton optyear 
         Caption         =   "2 Last Year"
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
         Left            =   5280
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   18
         Top             =   4320
         Width           =   1095
      End
      Begin VB.OptionButton optyear 
         Caption         =   "Last Year"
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
         Left            =   4080
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   17
         Top             =   4320
         Width           =   1095
      End
      Begin VB.OptionButton optyear 
         Caption         =   "This Year"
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
         Left            =   2760
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   16
         Top             =   4320
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton optyear 
         Caption         =   "All"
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
         Left            =   8760
         MaskColor       =   &H00FFFFFF&
         TabIndex        =   21
         Top             =   4320
         Width           =   735
      End
      Begin MSAdodcLib.Adodc adoi2 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi12 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi3 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi11 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi10 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi9 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi8 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi7 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi6 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi5 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoi4 
         Height          =   330
         Left            =   13680
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo1 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo12 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo11 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo10 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo9 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo8 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo7 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo6 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo5 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo4 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo3 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc adoo2 
         Height          =   330
         Left            =   15480
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador1 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador12 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador11 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador10 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador9 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador8 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador7 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador6 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador5 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador4 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador3 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ador2 
         Height          =   330
         Left            =   17520
         Top             =   12600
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
      Begin MSAdodcLib.Adodc ado4last 
         Height          =   330
         Left            =   13080
         Top             =   5760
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
      Begin VB.Label Label60 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "TOTAL SALES"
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
         Left            =   13080
         TabIndex        =   151
         Top             =   5205
         Width           =   1815
      End
      Begin VB.Line Line7 
         BorderWidth     =   5
         X1              =   13080
         X2              =   13080
         Y1              =   6240
         Y2              =   12840
      End
      Begin VB.Label Label26 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Book In"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   13080
         TabIndex        =   185
         Top             =   6240
         Width           =   1695
      End
      Begin VB.Label Label27 
         BackStyle       =   0  'Transparent
         Caption         =   "Transaction Overview :"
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
         Left            =   120
         TabIndex        =   184
         Top             =   4335
         Width           =   2775
      End
      Begin VB.Line Line2 
         BorderWidth     =   5
         X1              =   14880
         X2              =   14880
         Y1              =   6240
         Y2              =   12840
      End
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JAN"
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
         Left            =   13080
         TabIndex        =   183
         Top             =   7140
         Width           =   615
      End
      Begin VB.Label Label30 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "FEB"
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
         Left            =   13080
         TabIndex        =   182
         Top             =   7620
         Width           =   615
      End
      Begin VB.Label Label31 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "MAR"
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
         Left            =   13080
         TabIndex        =   181
         Top             =   8115
         Width           =   615
      End
      Begin VB.Label Label32 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "APR"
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
         Left            =   13080
         TabIndex        =   180
         Top             =   8595
         Width           =   615
      End
      Begin VB.Label Label33 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "MAY"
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
         Left            =   13080
         TabIndex        =   179
         Top             =   9060
         Width           =   615
      End
      Begin VB.Label Label34 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JUN"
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
         Left            =   13080
         TabIndex        =   178
         Top             =   9555
         Width           =   615
      End
      Begin VB.Label Label35 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JUL"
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
         Left            =   13080
         TabIndex        =   177
         Top             =   10020
         Width           =   615
      End
      Begin VB.Label Label36 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "AGT"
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
         Left            =   13080
         TabIndex        =   176
         Top             =   10515
         Width           =   615
      End
      Begin VB.Label Label37 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "SEP"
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
         Left            =   13080
         TabIndex        =   175
         Top             =   10995
         Width           =   615
      End
      Begin VB.Label Label38 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "OCT"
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
         Left            =   13080
         TabIndex        =   174
         Top             =   11475
         Width           =   615
      End
      Begin VB.Label Label39 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "NOV"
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
         Left            =   13080
         TabIndex        =   173
         Top             =   11925
         Width           =   615
      End
      Begin VB.Label Label40 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "DEC"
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
         Left            =   13080
         TabIndex        =   172
         Top             =   12420
         Width           =   615
      End
      Begin VB.Label Label41 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "THIS YEAR"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   13080
         TabIndex        =   171
         Top             =   6600
         Width           =   1695
      End
      Begin VB.Label Label25 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Book Out"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   14880
         TabIndex        =   170
         Top             =   6240
         Width           =   1695
      End
      Begin VB.Label Label28 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JAN"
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
         Left            =   14880
         TabIndex        =   169
         Top             =   7140
         Width           =   615
      End
      Begin VB.Label Label42 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "FEB"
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
         Left            =   14880
         TabIndex        =   168
         Top             =   7620
         Width           =   615
      End
      Begin VB.Label Label43 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "MAR"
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
         Left            =   14880
         TabIndex        =   167
         Top             =   8115
         Width           =   615
      End
      Begin VB.Label Label44 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "APR"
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
         Left            =   14880
         TabIndex        =   166
         Top             =   8595
         Width           =   615
      End
      Begin VB.Label Label45 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "MAY"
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
         Left            =   14880
         TabIndex        =   165
         Top             =   9060
         Width           =   615
      End
      Begin VB.Label Label46 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JUN"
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
         Left            =   14880
         TabIndex        =   164
         Top             =   9555
         Width           =   615
      End
      Begin VB.Label Label47 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JUL"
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
         Left            =   14880
         TabIndex        =   163
         Top             =   10020
         Width           =   615
      End
      Begin VB.Label Label48 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "AGT"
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
         Left            =   14880
         TabIndex        =   162
         Top             =   10515
         Width           =   615
      End
      Begin VB.Label Label49 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "SEP"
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
         Left            =   14880
         TabIndex        =   161
         Top             =   10995
         Width           =   615
      End
      Begin VB.Label Label50 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "OCT"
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
         Left            =   14880
         TabIndex        =   160
         Top             =   11475
         Width           =   615
      End
      Begin VB.Label Label51 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "NOV"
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
         Left            =   14880
         TabIndex        =   159
         Top             =   11925
         Width           =   615
      End
      Begin VB.Label Label52 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "DEC"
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
         Left            =   14880
         TabIndex        =   158
         Top             =   12420
         Width           =   615
      End
      Begin VB.Label Label53 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "THIS YEAR"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   14880
         TabIndex        =   157
         Top             =   6600
         Width           =   1695
      End
      Begin VB.Line Line3 
         BorderWidth     =   5
         X1              =   18360
         X2              =   13080
         Y1              =   5040
         Y2              =   5040
      End
      Begin VB.Label lbltot 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "This Year"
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
         Index           =   0
         Left            =   13050
         TabIndex        =   156
         Top             =   5760
         Width           =   735
      End
      Begin VB.Label lbltot 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Last Year"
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
         Index           =   1
         Left            =   14880
         TabIndex        =   155
         Top             =   5205
         Width           =   615
      End
      Begin VB.Label lbltot 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "2 Last Year"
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
         Index           =   2
         Left            =   14880
         TabIndex        =   154
         Top             =   5670
         Width           =   615
      End
      Begin VB.Label lbltot 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "3 Last Year"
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
         Index           =   3
         Left            =   16680
         TabIndex        =   153
         Top             =   5205
         Width           =   615
      End
      Begin VB.Label lbltot 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "4 Last Year"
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
         Index           =   4
         Left            =   16680
         TabIndex        =   152
         Top             =   5670
         Width           =   615
      End
      Begin VB.Line Line4 
         BorderWidth     =   5
         X1              =   13080
         X2              =   13080
         Y1              =   5040
         Y2              =   6240
      End
      Begin VB.Line Line5 
         BorderWidth     =   5
         X1              =   18360
         X2              =   13080
         Y1              =   6240
         Y2              =   6240
      End
      Begin VB.Line Line6 
         BorderWidth     =   5
         X1              =   16680
         X2              =   16680
         Y1              =   6240
         Y2              =   12840
      End
      Begin VB.Label Label55 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "THIS YEAR"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   16680
         TabIndex        =   150
         Top             =   6600
         Width           =   1695
      End
      Begin VB.Label Label56 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "DEC"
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
         Left            =   16680
         TabIndex        =   149
         Top             =   12420
         Width           =   615
      End
      Begin VB.Label Label57 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "NOV"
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
         Left            =   16680
         TabIndex        =   148
         Top             =   11925
         Width           =   615
      End
      Begin VB.Label Label58 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "OCT"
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
         Left            =   16680
         TabIndex        =   147
         Top             =   11475
         Width           =   615
      End
      Begin VB.Label Label59 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "SEP"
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
         Left            =   16680
         TabIndex        =   146
         Top             =   10995
         Width           =   615
      End
      Begin VB.Label Label61 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "AGT"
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
         Left            =   16680
         TabIndex        =   145
         Top             =   10515
         Width           =   615
      End
      Begin VB.Label Label62 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JUL"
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
         Left            =   16680
         TabIndex        =   144
         Top             =   10020
         Width           =   615
      End
      Begin VB.Label Label63 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JUN"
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
         Left            =   16680
         TabIndex        =   143
         Top             =   9555
         Width           =   615
      End
      Begin VB.Label Label64 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "MAY"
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
         Left            =   16680
         TabIndex        =   142
         Top             =   9060
         Width           =   615
      End
      Begin VB.Label Label65 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "APR"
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
         Left            =   16680
         TabIndex        =   141
         Top             =   8595
         Width           =   615
      End
      Begin VB.Label Label66 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "MAR"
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
         Left            =   16680
         TabIndex        =   140
         Top             =   8115
         Width           =   615
      End
      Begin VB.Label Label67 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "FEB"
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
         Left            =   16680
         TabIndex        =   139
         Top             =   7620
         Width           =   615
      End
      Begin VB.Label Label68 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "JAN"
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
         Left            =   16680
         TabIndex        =   138
         Top             =   7140
         Width           =   615
      End
      Begin VB.Label Label69 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Returned"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   16680
         TabIndex        =   137
         Top             =   6240
         Width           =   1695
      End
      Begin VB.Label Label24 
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
         Height          =   495
         Left            =   -74760
         TabIndex        =   132
         Top             =   615
         Width           =   1455
      End
      Begin VB.Label lblmark 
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
         Left            =   -73200
         TabIndex        =   131
         Top             =   1560
         Visible         =   0   'False
         Width           =   135
         WordWrap        =   -1  'True
      End
      Begin VB.Label lblremark 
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
         Left            =   -74760
         TabIndex        =   130
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblstock 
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
         Height          =   375
         Left            =   -74760
         TabIndex        =   129
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblminstock 
         BackStyle       =   0  'Transparent
         Caption         =   "Min. Stock"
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
         Left            =   -74760
         TabIndex        =   128
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblenginetype 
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
         Height          =   375
         Left            =   -74760
         TabIndex        =   127
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lbllocation 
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
         Height          =   375
         Left            =   -74760
         TabIndex        =   126
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblmanufacturer 
         BackStyle       =   0  'Transparent
         Caption         =   "Manufacturer"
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
         Left            =   -74760
         TabIndex        =   125
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lbltype 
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
         Height          =   375
         Left            =   -74760
         TabIndex        =   124
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lbldescription 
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
         Height          =   375
         Left            =   -74760
         TabIndex        =   123
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblrespn 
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
         Height          =   375
         Left            =   -74760
         TabIndex        =   122
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
      End
      Begin VB.Label lblpartno 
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
         Height          =   375
         Left            =   -74760
         TabIndex        =   121
         Top             =   1560
         Visible         =   0   'False
         Width           =   1575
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
         Height          =   375
         Left            =   10080
         TabIndex        =   120
         Top             =   2640
         Width           =   135
      End
      Begin VB.Label Label22 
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
         Left            =   8760
         TabIndex        =   119
         Top             =   2640
         Width           =   1215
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
         Height          =   375
         Left            =   15000
         TabIndex        =   118
         Top             =   1680
         Width           =   135
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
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
         Left            =   13800
         TabIndex        =   117
         Top             =   1680
         Width           =   1095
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
         Height          =   375
         Left            =   10080
         TabIndex        =   116
         Top             =   1725
         Width           =   135
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Stock"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   240
         TabIndex        =   115
         Top             =   2730
         Width           =   1215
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
         Height          =   375
         Left            =   10080
         TabIndex        =   114
         Top             =   2205
         Width           =   135
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "Min. Stock"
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
         Left            =   8760
         TabIndex        =   113
         Top             =   2205
         Width           =   1215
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
         Height          =   375
         Left            =   15000
         TabIndex        =   112
         Top             =   765
         Width           =   135
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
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
         Height          =   375
         Left            =   13320
         TabIndex        =   111
         Top             =   1260
         Width           =   1575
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
         Height          =   375
         Left            =   15000
         TabIndex        =   110
         Top             =   1245
         Width           =   135
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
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
         Height          =   375
         Left            =   13680
         TabIndex        =   109
         Top             =   720
         Width           =   1215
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
         Height          =   375
         Left            =   1560
         TabIndex        =   108
         Top             =   2820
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
         Height          =   375
         Left            =   10080
         TabIndex        =   107
         Top             =   1245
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
         Height          =   375
         Left            =   1560
         TabIndex        =   106
         Top             =   1245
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
         Height          =   375
         Left            =   5880
         TabIndex        =   105
         Top             =   720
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
         Height          =   375
         Left            =   1560
         TabIndex        =   104
         Top             =   765
         Width           =   135
      End
      Begin VB.Label Label6 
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
         Height          =   375
         Left            =   8760
         TabIndex        =   103
         Top             =   1725
         Width           =   1095
      End
      Begin VB.Label Label5 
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
         Height          =   375
         Left            =   8760
         TabIndex        =   102
         Top             =   1245
         Width           =   855
      End
      Begin VB.Label Label4 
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
         Height          =   375
         Left            =   240
         TabIndex        =   101
         Top             =   1245
         Width           =   1455
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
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
         Height          =   375
         Left            =   4800
         TabIndex        =   100
         Top             =   765
         Width           =   975
      End
      Begin VB.Label Label2 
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
         Height          =   375
         Left            =   240
         TabIndex        =   99
         Top             =   765
         Width           =   1455
      End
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
      Caption         =   "P A R T S"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   36
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   240
      TabIndex        =   98
      Top             =   0
      Width           =   18615
   End
End
Attribute VB_Name = "frmparts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmddelete_Click()
    If cmddelete.Caption = "Delete Parts" Then
        cmdnew.Enabled = False
        cmdnew.Caption = "New Parts"
        cmdedit.Caption = "Cancel"
        cmdedit.Enabled = True
        cmddelete.Enabled = True
        cmddelete.Caption = "Delete"
        txtpartno.Text = ""
        txtpartno.SetFocus
        ElseIf cmddelete.Caption = "Delete" Then
            adoproc.RecordSource = "call proc_delete_parts('" & txtpartno.Text & "')"
            adoproc.Refresh
            MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Delete Parts Data"
            cmdnew.Enabled = True
            cmdnew.Caption = "New Parts"
            cmdedit.Caption = "Edit Parts"
            cmdedit.Enabled = True
            cmddelete.Enabled = True
            cmddelete.Caption = "Delete Parts"
            txtpartno.Text = ""
            txtpartno.SetFocus
    End If
End Sub

Private Sub cmdedit_Click()
    If cmdedit.Caption = "Edit Parts" Then
        cmdnew.Caption = "Update"
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        txtrespn.Enabled = True
        txtdescription.Enabled = True
        txttype.Enabled = True
        txtmanufacturer.Enabled = True
        txtlocation.Enabled = True
        txtenginetype.Enabled = True
        txtminstock.Enabled = True
        txtremark.Enabled = True
        txtpartno.Text = ""
        txtpartno.SetFocus
        ElseIf cmdedit.Caption = "Cancel" Then
            cmdnew.Caption = "New Parts"
            cmdnew.Enabled = True
            cmdedit.Caption = "Edit Parts"
            cmddelete.Caption = "Delete Parts"
            cmddelete.Enabled = True
            txtrespn.Enabled = False
            txtdescription.Enabled = False
            txttype.Enabled = False
            txtmanufacturer.Enabled = False
            txtlocation.Enabled = False
            txtenginetype.Enabled = False
            txtminstock.Enabled = False
            txtremark.Enabled = False
            txtpartno.Text = ""
            txtpartno.SetFocus
    End If
End Sub

Private Sub cmdnew_Click()
    If cmdnew.Caption = "New Parts" Then
        cmdnew.Caption = "Save"
        cmdedit.Caption = "Cancel"
        cmddelete.Enabled = False
        txtrespn.Enabled = True
        txtdescription.Enabled = True
        txttype.Enabled = True
        txtmanufacturer.Enabled = True
        txtlocation.Enabled = True
        txtenginetype.Enabled = True
        txtminstock.Enabled = True
        txtremark.Enabled = True
        txtpartno.Text = ""
        txtpartno.SetFocus
        ElseIf cmdnew.Caption = "Save" Then
            If txtpartno.Text = "" Then
                MsgBox "Part No cannot be empty!", vbOKOnly, "New Parts"
                txtpartno.SetFocus
                ElseIf txtdescription.Text = "" Then
                    MsgBox "Part's Description cannot be empty!", vbOKOnly, "New Parts"
                    txtdescription.SetFocus
                    
                        Else
                            If txtrespn.Text = "" Then
                                txtrespn.Text = " "
                            End If
                            If txttype.Text = "" Then
                                txttype.Text = " "
                            End If
                            If txtmanufacturer.Text = "" Then
                                txtmanufacturer.Text = " "
                            End If
                            If txtlocation.Text = "" Then
                                txtlocation.Text = " "
                            End If
                            If txtenginetype.Text = "" Then
                                txtenginetype.Text = " "
                            End If
                            If txtminstock.Text = "" Then
                                txtminstock.Text = "0"
                            End If
                            If txtremark = "" Then
                                txtremark.Text = " "
                            End If
                            adoupdate.RecordSource = "call proc_new_no_update('" & txtkode.Text & "')"
                            adoupdate.Refresh
                            txtnoupdate.Text = adoupdate.Recordset.Fields(0).Value
                            adoproc.RecordSource = "call proc_insert_parts('" & txtpartno.Text & "', '" & txtrespn.Text & "', '" & txtdescription.Text & "', '" & txttype.Text & "', '" & txtmanufacturer.Text & "', '" & txtlocation.Text & "', '" & txtenginetype.Text & "', '" & txtminstock.Text & "', '0', '" & txtremark.Text & "', '" & txtuser.Text & "', '" & txtnoupdate.Text & "', curdate())"
                            adoproc.Refresh
                            MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Insert New Parts"
                            cmdnew.Caption = "New Parts"
                            cmdedit.Caption = "Edit Parts"
                            cmddelete.Enabled = True
                            txtrespn.Enabled = False
                            txtdescription.Enabled = False
                            txttype.Enabled = False
                            txtmanufacturer.Enabled = False
                            txtlocation.Enabled = False
                            txtenginetype.Enabled = False
                            txtminstock.Enabled = False
                            txtremark.Enabled = False
                            txtpartno.Text = ""
                            txtpartno.SetFocus
            End If
            ElseIf cmdnew.Caption = "Update" Then
                If txtpartno.Text = "" Then
                MsgBox "Part No cannot be empty!", vbOKOnly, "New Parts"
                txtpartno.SetFocus
                ElseIf txtdescription.Text = "" Then
                    MsgBox "Part's Description cannot be empty!", vbOKOnly, "New Parts"
                    txtdescription.SetFocus
                    Else
                            If txtrespn.Text = "" Then
                                txtrespn.Text = " "
                            End If
                            If txttype.Text = "" Then
                                txttype.Text = " "
                            End If
                            If txtmanufacturer.Text = "" Then
                                txtmanufacturer.Text = " "
                            End If
                            If txtlocation.Text = "" Then
                                txtlocation.Text = " "
                            End If
                            If txtenginetype.Text = "" Then
                                txtenginetype.Text = " "
                            End If
                            If txtminstock.Text = "" Then
                                txtminstock.Text = "0"
                            End If
                            If txtremark = "" Then
                                txtremark.Text = " "
                            End If
                            adoupdate.RecordSource = "call proc_new_no_update('" & txtkode.Text & "')"
                            adoupdate.Refresh
                            txtnoupdate.Text = adoupdate.Recordset.Fields(0).Value
                            adoproc.RecordSource = "call proc_update_parts('" & txtpartno.Text & "', '" & txtrespn.Text & "', '" & txtdescription.Text & "', '" & txttype.Text & "', '" & txtmanufacturer.Text & "', '" & txtlocation.Text & "', '" & txtenginetype.Text & "', '" & txtminstock.Text & "', '" & txtremark.Text & "', '" & txtuser.Text & "', '" & txtnoupdate.Text & "', curdate())"
                            adoproc.Refresh
                            MsgBox adoproc.Recordset.Fields(0).Value, vbOKOnly, "Update Parts"
                            cmdnew.Caption = "New Parts"
                            cmdedit.Caption = "Edit Parts"
                            cmddelete.Enabled = True
                            txtrespn.Enabled = False
                            txtdescription.Enabled = False
                            txttype.Enabled = False
                            txtmanufacturer.Enabled = False
                            txtlocation.Enabled = False
                            txtenginetype.Enabled = False
                            txtminstock.Enabled = False
                            txtremark.Enabled = False
                            txtpartno.Text = ""
                            txtpartno.SetFocus
            End If
        
    End If
End Sub

Private Sub Command1_Click()
    frmupdatedparts.Show
    frmupdatedparts.Left = 0
    frmupdatedparts.Top = 0
End Sub

Private Sub dgtransaksi_Change()
    dgtransaksi.Columns(0).DataFormat = Format$(Date, "dd-MM-yyyy")
End Sub

Private Sub Form_Load()
    connect "localhost", "3306", "ea_inventory", "root", "eabandung"
    
    txtkode.Text = Format$(Date, "YYYYMMDD")
    txtdate.Text = Date
    
    adoproc.ConnectionString = s
    adoproc.CommandType = adCmdText
    
    adoupdate.ConnectionString = s
    adoupdate.CommandType = adCmdText
    
    adouser.ConnectionString = s
    adouser.CommandType = adCmdText
    adouser.RecordSource = "select initial from user where user_name = '" & Mid(frmmainmenu.Caption, 41, 5) & "'"
    adouser.Refresh
    txtuser.Text = adouser.Recordset.Fields(0).Value
    
    adoparts.ConnectionString = s
    adoparts.CommandType = adCmdText
    
    adodetail.ConnectionString = s
    adodetail.CommandType = adCmdText
    
    adotransaction.ConnectionString = s
    adotransaction.CommandType = adCmdText
    adotransaction.RecordSource = "select '' as 'Date', '' as 'Qty', '' as 'No', '' as 'Customer/Supplier', '' as 'Contract No.', '' as 'Remark', '' as 'Booked', '' as 'Input By'"
    adotransaction.Refresh
    
    optyear(1).Caption = Format$(Date, "YYYY")
    optyear(2).Caption = Format$(Date, "YYYY") - 1
    optyear(3).Caption = Format$(Date, "YYYY") - 2
    optyear(4).Caption = Format$(Date, "YYYY") - 3
    optyear(5).Caption = Format$(Date, "YYYY") - 4
    lbltot(0).Caption = Format$(Date, "YYYY")
    lbltot(1).Caption = Format$(Date, "YYYY") - 1
    lbltot(2).Caption = Format$(Date, "YYYY") - 2
    lbltot(3).Caption = Format$(Date, "YYYY") - 3
    lbltot(4).Caption = Format$(Date, "YYYY") - 4
    
    adonow.ConnectionString = s
    adonow.CommandType = adCmdText
    adolast.ConnectionString = s
    adolast.CommandType = adCmdText
    ado2last.ConnectionString = s
    ado2last.CommandType = adCmdText
    ado3last.ConnectionString = s
    ado3last.CommandType = adCmdText
    ado4last.ConnectionString = s
    ado4last.CommandType = adCmdText
    
    adoi1.ConnectionString = s
    adoi1.CommandType = adCmdText
    adoi2.ConnectionString = s
    adoi2.CommandType = adCmdText
    adoi3.ConnectionString = s
    adoi3.CommandType = adCmdText
    adoi4.ConnectionString = s
    adoi4.CommandType = adCmdText
    adoi5.ConnectionString = s
    adoi5.CommandType = adCmdText
    adoi6.ConnectionString = s
    adoi6.CommandType = adCmdText
    adoi7.ConnectionString = s
    adoi7.CommandType = adCmdText
    adoi8.ConnectionString = s
    adoi8.CommandType = adCmdText
    adoi9.ConnectionString = s
    adoi9.CommandType = adCmdText
    adoi10.ConnectionString = s
    adoi10.CommandType = adCmdText
    adoi11.ConnectionString = s
    adoi11.CommandType = adCmdText
    adoi12.ConnectionString = s
    adoi12.CommandType = adCmdText
    
    adoo1.ConnectionString = s
    adoo1.CommandType = adCmdText
    adoo2.ConnectionString = s
    adoo2.CommandType = adCmdText
    adoo3.ConnectionString = s
    adoo3.CommandType = adCmdText
    adoo4.ConnectionString = s
    adoo4.CommandType = adCmdText
    adoo5.ConnectionString = s
    adoo5.CommandType = adCmdText
    adoo6.ConnectionString = s
    adoo6.CommandType = adCmdText
    adoo7.ConnectionString = s
    adoo7.CommandType = adCmdText
    adoo8.ConnectionString = s
    adoo8.CommandType = adCmdText
    adoo9.ConnectionString = s
    adoo9.CommandType = adCmdText
    adoo10.ConnectionString = s
    adoo10.CommandType = adCmdText
    adoo11.ConnectionString = s
    adoo11.CommandType = adCmdText
    adoo12.ConnectionString = s
    adoo12.CommandType = adCmdText
    
    ador1.ConnectionString = s
    ador1.CommandType = adCmdText
    ador2.ConnectionString = s
    ador2.CommandType = adCmdText
    ador3.ConnectionString = s
    ador3.CommandType = adCmdText
    ador4.ConnectionString = s
    ador4.CommandType = adCmdText
    ador5.ConnectionString = s
    ador5.CommandType = adCmdText
    ador6.ConnectionString = s
    ador6.CommandType = adCmdText
    ador7.ConnectionString = s
    ador7.CommandType = adCmdText
    ador8.ConnectionString = s
    ador8.CommandType = adCmdText
    ador9.ConnectionString = s
    ador9.CommandType = adCmdText
    ador10.ConnectionString = s
    ador10.CommandType = adCmdText
    ador11.ConnectionString = s
    ador11.CommandType = adCmdText
    ador12.ConnectionString = s
    ador12.CommandType = adCmdText
    
    txtyear.Text = optyear(1).Caption
    txtmonth.Text = "%"
    
End Sub

Private Sub optmonth_Click(Index As Integer)
    Select Case Index
        Case 0:
            txtmonth.Text = "%"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 1:
            txtmonth.Text = "01"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 2:
            txtmonth.Text = "02"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 3:
            txtmonth.Text = "03"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 4:
            txtmonth.Text = "04"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 5:
            txtmonth.Text = "05"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 6:
            txtmonth.Text = "06"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 7:
            txtmonth.Text = "07"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 8:
            txtmonth.Text = "08"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 9:
            txtmonth.Text = "09"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 10:
            txtmonth.Text = "10"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 11:
            txtmonth.Text = "11"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
        Case 12:
            txtmonth.Text = "12"
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
    End Select
End Sub

Private Sub optparts_Click(Index As Integer)
    Select Case Index
        Case 0:
            lblmark.Visible = True
            lblpartno.Visible = True
            txtpartnodata.Visible = True
            txtpartnodata.SetFocus
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 1:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = True
            txtrespndata.Visible = True
            txtrespndata.SetFocus
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 2:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = True
            txtdescriptiondata.Visible = True
            txtdescriptiondata.SetFocus
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 3:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = True
            txttypedata.Visible = True
            txttypedata.SetFocus
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 4:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = True
            txtlocationdata.Visible = True
            txtlocationdata.SetFocus
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 5:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = True
            txtmanufacturerdata.Visible = True
            txtmanufacturerdata.SetFocus
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 6:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = True
            txtenginetypedata.Visible = True
            txtenginetypedata.SetFocus
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 7:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = True
            txtremarkdata.Visible = True
            txtremarkdata.SetFocus
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 8:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = True
            txtstockdata.Visible = True
            txtstockdata.SetFocus
            lblminstock.Visible = False
            txtminstockdata.Visible = False
        Case 9:
            lblmark.Visible = True
            lblpartno.Visible = False
            txtpartnodata.Visible = False
            lblrespn.Visible = False
            txtrespndata.Visible = False
            lbldescription.Visible = False
            txtdescriptiondata.Visible = False
            lbltype.Visible = False
            txttypedata.Visible = False
            lbllocation.Visible = False
            txtlocationdata.Visible = False
            lblmanufacturer.Visible = False
            txtmanufacturerdata.Visible = False
            lblenginetype.Visible = False
            txtenginetypedata.Visible = False
            lblremark.Visible = False
            txtremarkdata.Visible = False
            lblstock.Visible = False
            txtstockdata.Visible = False
            lblminstock.Visible = True
            txtminstockdata.Visible = True
            txtminstockdata.SetFocus
    End Select
End Sub

Private Sub optyear_Click(Index As Integer)
    If tabparts.Tab = 0 Then
        Select Case Index
                Case 0:
                    txtyear.Text = "%"
                    adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' order by date, no"
                    adotransaction.Refresh
            adoi1.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoi1.Refresh
            adoi2.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoi2.Refresh
            adoi3.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoi3.Refresh
            adoi4.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoi4.Refresh
            adoi5.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoi5.Refresh
            adoi6.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoi6.Refresh
            adoi7.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoi7.Refresh
            adoi8.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoi8.Refresh
            adoi9.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoi9.Refresh
            adoi10.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoi10.Refresh
            adoi11.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoi11.Refresh
            adoi12.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoi12.Refresh
            
            adoo1.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoo1.Refresh
            adoo2.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoo2.Refresh
            adoo3.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoo3.Refresh
            adoo4.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoo4.Refresh
            adoo5.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoo5.Refresh
            adoo6.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoo6.Refresh
            adoo7.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoo7.Refresh
            adoo8.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoo8.Refresh
            adoo9.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoo9.Refresh
            adoo10.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoo10.Refresh
            adoo11.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoo11.Refresh
            adoo12.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoo12.Refresh
            
            ador1.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            ador1.Refresh
            ador2.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            ador2.Refresh
            ador3.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            ador3.Refresh
            ador4.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            ador4.Refresh
            ador5.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            ador5.Refresh
            ador6.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            ador6.Refresh
            ador7.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            ador7.Refresh
            ador8.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            ador8.Refresh
            ador9.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            ador9.Refresh
            ador10.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            ador10.Refresh
            ador11.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            ador11.Refresh
            ador12.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            ador12.Refresh
            optmonth(0).Enabled = False
            optmonth(1).Enabled = False
            optmonth(2).Enabled = False
            optmonth(3).Enabled = False
            optmonth(4).Enabled = False
            optmonth(5).Enabled = False
            optmonth(6).Enabled = False
            optmonth(7).Enabled = False
            optmonth(8).Enabled = False
            optmonth(9).Enabled = False
            optmonth(10).Enabled = False
            optmonth(11).Enabled = False
            optmonth(12).Enabled = False
                Case 1:
                    txtyear.Text = optyear(1).Caption
                    adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) = '" & optyear(1).Caption & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) = '" & optyear(1).Caption _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & optyear(1).Caption & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
                    adotransaction.Refresh
            adoi1.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoi1.Refresh
            adoi2.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoi2.Refresh
            adoi3.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoi3.Refresh
            adoi4.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoi4.Refresh
            adoi5.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoi5.Refresh
            adoi6.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoi6.Refresh
            adoi7.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoi7.Refresh
            adoi8.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoi8.Refresh
            adoi9.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoi9.Refresh
            adoi10.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoi10.Refresh
            adoi11.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoi11.Refresh
            adoi12.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoi12.Refresh
            
            adoo1.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoo1.Refresh
            adoo2.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoo2.Refresh
            adoo3.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoo3.Refresh
            adoo4.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoo4.Refresh
            adoo5.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoo5.Refresh
            adoo6.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoo6.Refresh
            adoo7.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoo7.Refresh
            adoo8.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoo8.Refresh
            adoo9.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoo9.Refresh
            adoo10.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoo10.Refresh
            adoo11.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoo11.Refresh
            adoo12.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoo12.Refresh
            
            ador1.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            ador1.Refresh
            ador2.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            ador2.Refresh
            ador3.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            ador3.Refresh
            ador4.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            ador4.Refresh
            ador5.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            ador5.Refresh
            ador6.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            ador6.Refresh
            ador7.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            ador7.Refresh
            ador8.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            ador8.Refresh
            ador9.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            ador9.Refresh
            ador10.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            ador10.Refresh
            ador11.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            ador11.Refresh
            ador12.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            ador12.Refresh
            optmonth(0).Enabled = True
            optmonth(1).Enabled = True
            optmonth(2).Enabled = True
            optmonth(3).Enabled = True
            optmonth(4).Enabled = True
            optmonth(5).Enabled = True
            optmonth(6).Enabled = True
            optmonth(7).Enabled = True
            optmonth(8).Enabled = True
            optmonth(9).Enabled = True
            optmonth(10).Enabled = True
            optmonth(11).Enabled = True
            optmonth(12).Enabled = True
                Case 2:
                    txtyear.Text = optyear(2).Caption
                    adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) = '" & optyear(2).Caption & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) = '" & optyear(2).Caption _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & optyear(2).Caption & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
                    adotransaction.Refresh
            adoi1.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoi1.Refresh
            adoi2.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoi2.Refresh
            adoi3.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoi3.Refresh
            adoi4.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoi4.Refresh
            adoi5.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoi5.Refresh
            adoi6.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoi6.Refresh
            adoi7.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoi7.Refresh
            adoi8.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoi8.Refresh
            adoi9.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoi9.Refresh
            adoi10.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoi10.Refresh
            adoi11.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoi11.Refresh
            adoi12.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoi12.Refresh
            
            adoo1.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoo1.Refresh
            adoo2.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoo2.Refresh
            adoo3.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoo3.Refresh
            adoo4.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoo4.Refresh
            adoo5.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoo5.Refresh
            adoo6.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoo6.Refresh
            adoo7.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoo7.Refresh
            adoo8.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoo8.Refresh
            adoo9.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoo9.Refresh
            adoo10.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoo10.Refresh
            adoo11.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoo11.Refresh
            adoo12.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoo12.Refresh
            
            ador1.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            ador1.Refresh
            ador2.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            ador2.Refresh
            ador3.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            ador3.Refresh
            ador4.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            ador4.Refresh
            ador5.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            ador5.Refresh
            ador6.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            ador6.Refresh
            ador7.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            ador7.Refresh
            ador8.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            ador8.Refresh
            ador9.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            ador9.Refresh
            ador10.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            ador10.Refresh
            ador11.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            ador11.Refresh
            ador12.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            ador12.Refresh
            optmonth(0).Enabled = True
            optmonth(1).Enabled = True
            optmonth(2).Enabled = True
            optmonth(3).Enabled = True
            optmonth(4).Enabled = True
            optmonth(5).Enabled = True
            optmonth(6).Enabled = True
            optmonth(7).Enabled = True
            optmonth(8).Enabled = True
            optmonth(9).Enabled = True
            optmonth(10).Enabled = True
            optmonth(11).Enabled = True
            optmonth(12).Enabled = True
                Case 3:
                    txtyear.Text = optyear(3).Caption
                    adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) = '" & optyear(3).Caption & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) = '" & optyear(3).Caption _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & optyear(3).Caption & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
                    adotransaction.Refresh
            adoi1.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoi1.Refresh
            adoi2.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoi2.Refresh
            adoi3.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoi3.Refresh
            adoi4.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoi4.Refresh
            adoi5.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoi5.Refresh
            adoi6.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoi6.Refresh
            adoi7.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoi7.Refresh
            adoi8.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoi8.Refresh
            adoi9.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoi9.Refresh
            adoi10.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoi10.Refresh
            adoi11.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoi11.Refresh
            adoi12.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoi12.Refresh
            
            adoo1.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoo1.Refresh
            adoo2.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoo2.Refresh
            adoo3.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoo3.Refresh
            adoo4.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoo4.Refresh
            adoo5.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoo5.Refresh
            adoo6.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoo6.Refresh
            adoo7.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoo7.Refresh
            adoo8.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoo8.Refresh
            adoo9.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoo9.Refresh
            adoo10.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoo10.Refresh
            adoo11.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoo11.Refresh
            adoo12.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoo12.Refresh
            
            ador1.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            ador1.Refresh
            ador2.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            ador2.Refresh
            ador3.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            ador3.Refresh
            ador4.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            ador4.Refresh
            ador5.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            ador5.Refresh
            ador6.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            ador6.Refresh
            ador7.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            ador7.Refresh
            ador8.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            ador8.Refresh
            ador9.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            ador9.Refresh
            ador10.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            ador10.Refresh
            ador11.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            ador11.Refresh
            ador12.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            ador12.Refresh
            optmonth(0).Enabled = True
            optmonth(1).Enabled = True
            optmonth(2).Enabled = True
            optmonth(3).Enabled = True
            optmonth(4).Enabled = True
            optmonth(5).Enabled = True
            optmonth(6).Enabled = True
            optmonth(7).Enabled = True
            optmonth(8).Enabled = True
            optmonth(9).Enabled = True
            optmonth(10).Enabled = True
            optmonth(11).Enabled = True
            optmonth(12).Enabled = True
                Case 4:
                    txtyear.Text = optyear(4).Caption
                    adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) = '" & optyear(4).Caption & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) = '" & optyear(4).Caption _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & optyear(4).Caption & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
                    adotransaction.Refresh
            adoi1.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoi1.Refresh
            adoi2.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoi2.Refresh
            adoi3.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoi3.Refresh
            adoi4.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoi4.Refresh
            adoi5.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoi5.Refresh
            adoi6.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoi6.Refresh
            adoi7.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoi7.Refresh
            adoi8.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoi8.Refresh
            adoi9.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoi9.Refresh
            adoi10.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoi10.Refresh
            adoi11.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoi11.Refresh
            adoi12.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoi12.Refresh
            
            adoo1.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoo1.Refresh
            adoo2.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoo2.Refresh
            adoo3.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoo3.Refresh
            adoo4.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoo4.Refresh
            adoo5.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoo5.Refresh
            adoo6.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoo6.Refresh
            adoo7.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoo7.Refresh
            adoo8.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoo8.Refresh
            adoo9.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoo9.Refresh
            adoo10.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoo10.Refresh
            adoo11.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoo11.Refresh
            adoo12.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoo12.Refresh
            
            ador1.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            ador1.Refresh
            ador2.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            ador2.Refresh
            ador3.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            ador3.Refresh
            ador4.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            ador4.Refresh
            ador5.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            ador5.Refresh
            ador6.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            ador6.Refresh
            ador7.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            ador7.Refresh
            ador8.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            ador8.Refresh
            ador9.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            ador9.Refresh
            ador10.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            ador10.Refresh
            ador11.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            ador11.Refresh
            ador12.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            ador12.Refresh
            optmonth(0).Enabled = True
            optmonth(1).Enabled = True
            optmonth(2).Enabled = True
            optmonth(3).Enabled = True
            optmonth(4).Enabled = True
            optmonth(5).Enabled = True
            optmonth(6).Enabled = True
            optmonth(7).Enabled = True
            optmonth(8).Enabled = True
            optmonth(9).Enabled = True
            optmonth(10).Enabled = True
            optmonth(11).Enabled = True
            optmonth(12).Enabled = True
                Case 5:
                    txtyear.Text = optyear(5).Caption
                    adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) = '" & optyear(5).Caption & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) = '" & optyear(5).Caption _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & optyear(5).Caption & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
                    adotransaction.Refresh
            adoi1.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoi1.Refresh
            adoi2.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoi2.Refresh
            adoi3.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoi3.Refresh
            adoi4.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoi4.Refresh
            adoi5.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoi5.Refresh
            adoi6.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoi6.Refresh
            adoi7.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoi7.Refresh
            adoi8.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoi8.Refresh
            adoi9.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoi9.Refresh
            adoi10.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoi10.Refresh
            adoi11.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoi11.Refresh
            adoi12.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoi12.Refresh
            
            adoo1.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoo1.Refresh
            adoo2.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoo2.Refresh
            adoo3.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoo3.Refresh
            adoo4.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoo4.Refresh
            adoo5.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoo5.Refresh
            adoo6.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoo6.Refresh
            adoo7.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoo7.Refresh
            adoo8.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoo8.Refresh
            adoo9.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoo9.Refresh
            adoo10.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoo10.Refresh
            adoo11.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoo11.Refresh
            adoo12.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoo12.Refresh
            
            ador1.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            ador1.Refresh
            ador2.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            ador2.Refresh
            ador3.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            ador3.Refresh
            ador4.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            ador4.Refresh
            ador5.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            ador5.Refresh
            ador6.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            ador6.Refresh
            ador7.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            ador7.Refresh
            ador8.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            ador8.Refresh
            ador9.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            ador9.Refresh
            ador10.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            ador10.Refresh
            ador11.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            ador11.Refresh
            ador12.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            ador12.Refresh
            optmonth(0).Enabled = True
            optmonth(1).Enabled = True
            optmonth(2).Enabled = True
            optmonth(3).Enabled = True
            optmonth(4).Enabled = True
            optmonth(5).Enabled = True
            optmonth(6).Enabled = True
            optmonth(7).Enabled = True
            optmonth(8).Enabled = True
            optmonth(9).Enabled = True
            optmonth(10).Enabled = True
            optmonth(11).Enabled = True
            optmonth(12).Enabled = True
            End Select
    End If
End Sub

Private Sub txtdescription_GotFocus()
    txtdescription.BackColor = &HC0FFFF
End Sub

Private Sub txtdescription_LostFocus()
    txtdescription.BackColor = &HFFFFFF
End Sub

Private Sub txtdescriptiondata_Change()
    adoparts.RecordSource = "select stock as 'Stock', description as 'Description', part_no as 'Part No', res_pn as 'Res P/N', type as 'Type', manufacturer as 'Made By', location as 'Location', engine_type as 'Engine Type', min_stock as 'Min Stock', remark as 'Remark', initial as 'Input By' from parts where description like '" & txtdescriptiondata.Text & "' order by(description)"
    adoparts.Refresh
End Sub

Private Sub txtenginetype_GotFocus()
    txtenginetype.BackColor = &HC0FFFF
End Sub

Private Sub txtenginetype_LostFocus()
    txtenginetype.BackColor = &HFFFFFF
End Sub

Private Sub txtenginetypedata_Change()
    adoparts.RecordSource = "select stock as 'Stock', engine_type as 'Engine Type', part_no as 'Part No', description as 'Description', res_pn as 'Res P/N', type as 'Type', manufacturer as 'Made By', location as 'Location', min_stock as 'Min Stock', remark as 'Remark', initial as 'Input By' from parts where engine_type like '" & txtenginetypedata.Text & "' order by(part_no)"
    adoparts.Refresh
End Sub

Private Sub txtlocation_GotFocus()
    txtlocation.BackColor = &HC0FFFF
End Sub

Private Sub txtlocation_LostFocus()
    txtlocation.BackColor = &HFFFFFF
End Sub

Private Sub txtlocationdata_Change()
    adoparts.RecordSource = "select stock as 'Stock', location as 'Location', part_no as 'Part No', description as 'Description', res_pn as 'Res P/N', type as 'Type', manufacturer as 'Made By', engine_type as 'Engine Type', min_stock as 'Min Stock', remark as 'Remark', initial as 'Input By' from parts where location like '" & txtlocationdata.Text & "' order by(part_no)"
    adoparts.Refresh
End Sub

Private Sub txtmanufacturer_GotFocus()
    txtmanufacturer.BackColor = &HC0FFFF
End Sub

Private Sub txtmanufacturer_LostFocus()
    txtmanufacturer.BackColor = &HFFFFFF
End Sub

Private Sub txtmanufacturerdata_Change()
    adoparts.RecordSource = "select stock as 'Stock', manufacturer as 'Made By', part_no as 'Part No', description as 'Description', res_pn as 'Res P/N', type as 'Type', location as 'Location', engine_type as 'Engine Type', min_stock as 'Min Stock', remark as 'Remark', initial as 'Input By' from parts where manufacturer like '" & txtmanufacturerdata.Text & "' order by(part_no)"
    adoparts.Refresh
End Sub

Private Sub txtminstock_GotFocus()
    txtminstock.BackColor = &HC0FFFF
End Sub

Private Sub txtminstock_LostFocus()
    txtminstock.BackColor = &HFFFFFF
End Sub

Private Sub txtminstockdata_Change()
    adoparts.RecordSource = "select stock as 'Stock', min_stock as 'Min Stock', part_no as 'Part No', description as 'Description', res_pn as 'Res P/N', type as 'Type', manufacturer as 'Made By', location as 'Location', engine_type as 'Engine Type', remark as 'Remark', initial as 'Input By' from parts where min_stock = '" & txtminstockdata.Text & "' order by(part_no)"
    adoparts.Refresh
End Sub

Private Sub txtpartno_Change()
    adodetail.RecordSource = "Select * from parts where part_no = '" & txtpartno.Text & "'"
    adodetail.Refresh
    If Not adodetail.Recordset.EOF Then
            txtrespn.Text = adodetail.Recordset.Fields(1).Value
            If txtrespn.Text = " " Then
                txtrespn.Text = ""
            End If
            txtdescription.Text = adodetail.Recordset.Fields(2).Value
            txttype.Text = adodetail.Recordset.Fields(3).Value
            If txttype.Text = " " Then
                txttype.Text = ""
            End If
            txtmanufacturer.Text = adodetail.Recordset.Fields(4).Value
            If txtmanufacturer.Text = " " Then
                txtmanufacturer.Text = ""
            End If
            txtlocation.Text = adodetail.Recordset.Fields(5).Value
            If txtlocation.Text = " " Then
                txtlocation.Text = ""
            End If
            txtenginetype.Text = adodetail.Recordset.Fields(6).Value
            If txtenginetype.Text = " " Then
                txtenginetype.Text = ""
            End If
            txtminstock.Text = adodetail.Recordset.Fields(7).Value
            txtstock.Text = adodetail.Recordset.Fields(8).Value
            txtremark.Text = adodetail.Recordset.Fields(9).Value
            If txtremark.Text = " " Then
                txtremark.Text = ""
            End If
            txtinput.Text = adodetail.Recordset.Fields(10).Value
            
            adotransaction.RecordSource = "select date_book_in as 'Date', qty_book_in as 'Qty', no_book_in as 'No', supplier as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_in as 'Booked', initial as 'Input By' from d_book_in inner join book_in using(no_book_in) where part_no = '" & txtpartno.Text & "'and substr(no_book_in,2,4) like '" & txtyear.Text & "' and substr(no_book_in,6,2) like '" & txtmonth.Text & "' union select date_book_out as 'Date', qty_book_out as 'Qty', no_book_out as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', book_out as 'Booked', initial as 'Input By' from d_book_out inner join book_out using(no_book_out) where part_no = '" & txtpartno.Text & "' and substr(no_book_out,2,4) like '" & txtyear.Text _
                        & "' and substr(no_book_out,6,2) like '" & txtmonth.Text & "' union select date_return_parts as 'Date', qty_return_parts as 'Qty', no_return_parts as 'No', customer as 'Customer/Supplier', no_po as 'Contract No.', remark as 'Remark', return_parts as 'Booked', initial as 'Input By' from d_return_parts inner join return_parts using(no_return_parts) where part_no = '" & txtpartno.Text & "' and substr(no_return_parts,2,4) like '" & txtyear.Text & "' and substr(no_return_parts,6,2) like '" & txtmonth.Text & "' order by date, no"
            adotransaction.Refresh
            
'            looping
            
            adonow.RecordSource = "select sum(qty_book_out) as 'total' from d_book_out where substr(no_book_out,2,4) = '" & optyear(1).Caption & "' and part_no = '" & txtpartno.Text & "'"
            adonow.Refresh
            
            adolast.RecordSource = "select sum(qty_book_out) as 'total' from d_book_out where substr(no_book_out,2,4) = '" & optyear(2).Caption & "' and part_no = '" & txtpartno.Text & "'"
            adolast.Refresh
            
            ado2last.RecordSource = "select sum(qty_book_out) as 'total' from d_book_out where substr(no_book_out,2,4) = '" & optyear(3).Caption & "' and part_no = '" & txtpartno.Text & "'"
            ado2last.Refresh
            
            adoi1.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoi1.Refresh
            adoi2.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoi2.Refresh
            adoi3.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoi3.Refresh
            adoi4.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoi4.Refresh
            adoi5.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoi5.Refresh
            adoi6.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoi6.Refresh
            adoi7.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoi7.Refresh
            adoi8.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoi8.Refresh
            adoi9.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoi9.Refresh
            adoi10.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoi10.Refresh
            adoi11.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoi11.Refresh
            adoi12.RecordSource = "select sum(qty_book_in) as 'in' from d_book_in where substr(no_book_in,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoi12.Refresh
            
            adoo1.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            adoo1.Refresh
            adoo2.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            adoo2.Refresh
            adoo3.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            adoo3.Refresh
            adoo4.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            adoo4.Refresh
            adoo5.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            adoo5.Refresh
            adoo6.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            adoo6.Refresh
            adoo7.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            adoo7.Refresh
            adoo8.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            adoo8.Refresh
            adoo9.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            adoo9.Refresh
            adoo10.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            adoo10.Refresh
            adoo11.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            adoo11.Refresh
            adoo12.RecordSource = "select sum(qty_book_out) as 'out' from d_book_out where substr(no_book_out,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            adoo12.Refresh
            
            ador1.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "01' and part_no = '" & txtpartno.Text & "'"
            ador1.Refresh
            ador2.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "02' and part_no = '" & txtpartno.Text & "'"
            ador2.Refresh
            ador3.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "03' and part_no = '" & txtpartno.Text & "'"
            ador3.Refresh
            ador4.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "04' and part_no = '" & txtpartno.Text & "'"
            ador4.Refresh
            ador5.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "05' and part_no = '" & txtpartno.Text & "'"
            ador5.Refresh
            ador6.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "06' and part_no = '" & txtpartno.Text & "'"
            ador6.Refresh
            ador7.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "07' and part_no = '" & txtpartno.Text & "'"
            ador7.Refresh
            ador8.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "08' and part_no = '" & txtpartno.Text & "'"
            ador8.Refresh
            ador9.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "09' and part_no = '" & txtpartno.Text & "'"
            ador9.Refresh
            ador10.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "10' and part_no = '" & txtpartno.Text & "'"
            ador10.Refresh
            ador11.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "11' and part_no = '" & txtpartno.Text & "'"
            ador11.Refresh
            ador12.RecordSource = "select sum(qty_return_parts) as 'return' from d_return_parts where substr(no_return_parts,2,6) like '" & txtyear.Text & "12' and part_no = '" & txtpartno.Text & "'"
            ador12.Refresh
            
            Else
                txtrespn.Text = ""
                txtdescription.Text = ""
                txttype.Text = ""
                txtmanufacturer.Text = ""
                txtlocation.Text = ""
                txtenginetype.Text = ""
                txtminstock.Text = ""
                txtstock.Text = ""
                txtremark.Text = ""
                txtinput.Text = ""
                adotransaction.RecordSource = "select '' as 'Date', '' as 'Qty', '' as 'No', '' as 'Customer/Supplier', '' as 'Contract No.', '' as 'Remark', '' as 'Booked', '' as 'Input By'"
                adotransaction.Refresh
                adonow.RecordSource = "select '' as 'total'"
                adonow.Refresh
                adolast.RecordSource = "select '' as 'total'"
                adolast.Refresh
                ado2last.RecordSource = "select '' as 'total'"
                ado2last.Refresh
                ado3last.RecordSource = "select '' as 'total'"
                ado3last.Refresh
                ado4last.RecordSource = "select '' as 'total'"
                ado4last.Refresh
                adoi1.RecordSource = "select '' as 'in'"
                adoi1.Refresh
                adoi2.RecordSource = "select '' as 'in'"
                adoi2.Refresh
                adoi3.RecordSource = "select '' as 'in'"
                adoi3.Refresh
                adoi4.RecordSource = "select '' as 'in'"
                adoi4.Refresh
                adoi5.RecordSource = "select '' as 'in'"
                adoi5.Refresh
                adoi6.RecordSource = "select '' as 'in'"
                adoi6.Refresh
                adoi7.RecordSource = "select '' as 'in'"
                adoi7.Refresh
                adoi8.RecordSource = "select '' as 'in'"
                adoi8.Refresh
                adoi9.RecordSource = "select '' as 'in'"
                adoi9.Refresh
                adoi10.RecordSource = "select '' as 'in'"
                adoi10.Refresh
                adoi11.RecordSource = "select '' as 'in'"
                adoi11.Refresh
                adoi12.RecordSource = "select '' as 'in'"
                adoi12.Refresh
                adoo1.RecordSource = "select '' as 'out'"
                adoo1.Refresh
                adoo2.RecordSource = "select '' as 'out'"
                adoo2.Refresh
                adoo3.RecordSource = "select '' as 'out'"
                adoo3.Refresh
                adoo4.RecordSource = "select '' as 'out'"
                adoo4.Refresh
                adoo5.RecordSource = "select '' as 'out'"
                adoo5.Refresh
                adoo6.RecordSource = "select '' as 'out'"
                adoo6.Refresh
                adoo7.RecordSource = "select '' as 'out'"
                adoo7.Refresh
                adoo8.RecordSource = "select '' as 'out'"
                adoo8.Refresh
                adoo9.RecordSource = "select '' as 'out'"
                adoo9.Refresh
                adoo10.RecordSource = "select '' as 'out'"
                adoo10.Refresh
                adoo11.RecordSource = "select '' as 'out'"
                adoo11.Refresh
                adoo12.RecordSource = "select '' as 'out'"
                adoo12.Refresh
                ador1.RecordSource = "select '' as 'return'"
                ador1.Refresh
                ador2.RecordSource = "select '' as 'return'"
                ador2.Refresh
                ador3.RecordSource = "select '' as 'return'"
                ador3.Refresh
                ador4.RecordSource = "select '' as 'return'"
                ador4.Refresh
                ador5.RecordSource = "select '' as 'return'"
                ador5.Refresh
                ador6.RecordSource = "select '' as 'return'"
                ador6.Refresh
                ador7.RecordSource = "select '' as 'return'"
                ador7.Refresh
                ador8.RecordSource = "select '' as 'return'"
                ador8.Refresh
                ador9.RecordSource = "select '' as 'return'"
                ador9.Refresh
                ador10.RecordSource = "select '' as 'return'"
                ador10.Refresh
                ador11.RecordSource = "select '' as 'return'"
                ador11.Refresh
                ador12.RecordSource = "select '' as 'return'"
                ador12.Refresh
    End If
End Sub

Private Sub txtpartno_GotFocus()
    txtpartno.BackColor = &HC0FFFF
End Sub

Private Sub txtpartno_LostFocus()
    txtpartno.BackColor = &HFFFFFF
End Sub

Private Sub txtpartnodata_Change()
    adoparts.RecordSource = "select stock as 'Stock', part_no as 'Part No', description as 'Description', res_pn as 'Res P/N', type as 'Type', manufacturer as 'Made By', location as 'Location', engine_type as 'Engine Type', min_stock as 'Min Stock', remark as 'Remark', initial as 'Input By' from parts where part_no like '" & txtpartnodata.Text & "' order by(part_no)"
    adoparts.Refresh
End Sub

Private Sub txtremarkdata_Change()
    adoparts.RecordSource = "select stock as 'Stock', remark as 'Remark', part_no as 'Part No', description as 'Description', res_pn as 'Res P/N', type as 'Type', manufacturer as 'Made By', location as 'Location', engine_type as 'Engine Type', min_stock as 'Min Stock', initial as 'Input By' from parts where remark like '" & txtremarkdata.Text & "' order by(part_no)"
    adoparts.Refresh
End Sub

Private Sub txtremark_GotFocus()
    txtremark.BackColor = &HC0FFFF
End Sub

Private Sub txtremark_LostFocus()
    txtremark.BackColor = &HFFFFFF
End Sub

Private Sub txtrespn_GotFocus()
    txtrespn.BackColor = &HC0FFFF
End Sub

Private Sub txtrespn_LostFocus()
    txtrespn.BackColor = &HFFFFFF
End Sub

Private Sub txtrespndata_Change()
    adoparts.RecordSource = "select stock as 'Stock', res_pn as 'Res P/N', part_no as 'Part No', description as 'Description', type as 'Type', manufacturer as 'Made By', location as 'Location', engine_type as 'Engine Type', min_stock as 'Min Stock', remark as 'Remark', initial as 'Input By' from parts where res_pn like '" & txtrespndata.Text & "' order by(res_pn)"
    adoparts.Refresh
End Sub

Private Sub txtstock_GotFocus()
    txtstock.BackColor = &HC0FFFF
End Sub

Private Sub txtstock_LostFocus()
    txtstock.BackColor = &HFFFFFF
End Sub

Private Sub txtstockdata_Change()
    adoparts.RecordSource = "select stock as 'Stock', part_no as 'Part No', description as 'Description', res_pn as 'Res P/N', type as 'Type', manufacturer as 'Made By', location as 'Location', engine_type as 'Engine Type', min_stock as 'Min Stock', remark as 'Remark', initial as 'Input By' from parts where stock = '" & txtstockdata.Text & "' order by(part_no)"
    adoparts.Refresh
End Sub

Private Sub txttype_GotFocus()
    txttype.BackColor = &HC0FFFF
End Sub

Private Sub txttype_LostFocus()
    txttype.BackColor = &HFFFFFF
End Sub

Private Sub txttypedata_Change()
    adoparts.RecordSource = "select stock as 'Stock', type as 'Type', part_no as 'Part No', description as 'Description', res_pn as 'Res P/N', manufacturer as 'Made By', location as 'Location', engine_type as 'Engine Type', min_stock as 'Min Stock', remark as 'Remark', initial as 'Input By' from parts where type like '" & txttypedata.Text & "' order by(part_no)"
    adoparts.Refresh
End Sub
