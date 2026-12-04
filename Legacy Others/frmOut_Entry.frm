VERSION 5.00
Object = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0"; "FM20.DLL"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "Mscomctl.ocx"
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Object = "{48E59290-9880-11CF-9754-00AA00C00908}#1.0#0"; "MSINET.OCX"
Begin VB.Form frmOut_Entry 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Exit"
   ClientHeight    =   9675
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   16395
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9675
   ScaleWidth      =   16395
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtCardCustomID 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   315
      Locked          =   -1  'True
      TabIndex        =   1
      Top             =   7425
      Visible         =   0   'False
      Width           =   2835
   End
   Begin VB.CommandButton cmdGetCardNo 
      Caption         =   "Read Again"
      Height          =   285
      Left            =   4665
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   120
      Width           =   1305
   End
   Begin VB.Timer myTMR 
      Interval        =   2000
      Left            =   7575
      Top             =   8100
   End
   Begin InetCtlsObjects.Inet ctlInet 
      Left            =   8070
      Top             =   7980
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin MSCommLib.MSComm MSComm1 
      Left            =   8790
      Top             =   8025
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      CommPort        =   5
      DTREnable       =   -1  'True
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   6330
      TabIndex        =   40
      Top             =   15
      Width           =   4950
      Begin VB.Image Img2 
         Appearance      =   0  'Flat
         Height          =   6315
         Left            =   0
         Stretch         =   -1  'True
         Top             =   420
         Width           =   4935
      End
      Begin VB.Label lbls 
         Alignment       =   2  'Center
         BackColor       =   &H00FFC0C0&
         Caption         =   "Entrance Picture"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   3
         Left            =   0
         TabIndex        =   41
         Top             =   105
         Width           =   4920
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   11385
      TabIndex        =   37
      Top             =   15
      Width           =   4950
      Begin VB.CommandButton cmdGetPicture 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         Caption         =   "Retake Picture"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1140
         Left            =   0
         Style           =   1  'Graphical
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   5595
         Width           =   4935
      End
      Begin VB.Label lbls 
         Alignment       =   2  'Center
         BackColor       =   &H00FFC0C0&
         Caption         =   "Exit Picture"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   2
         Left            =   0
         TabIndex        =   39
         Top             =   105
         Width           =   4920
      End
      Begin VB.Image Img1 
         Appearance      =   0  'Flat
         Height          =   5175
         Left            =   0
         Stretch         =   -1  'True
         Top             =   420
         Width           =   4935
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6765
      Left            =   75
      TabIndex        =   5
      Top             =   15
      Width           =   6165
      Begin VB.CheckBox chkDigitalPayment 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Digital Payment"
         BeginProperty Font 
            Name            =   "Segoe UI"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   630
         Left            =   225
         TabIndex        =   51
         Top             =   4590
         Width           =   1560
      End
      Begin VB.TextBox txtDesignation 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   3855
         Locked          =   -1  'True
         TabIndex        =   48
         Top             =   5400
         Width           =   1980
      End
      Begin VB.TextBox txtEmp 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   1875
         Locked          =   -1  'True
         TabIndex        =   47
         Top             =   5400
         Width           =   1980
      End
      Begin VB.CommandButton cmdLostCard 
         BackColor       =   &H00C0C0C0&
         Caption         =   "Lost Card"
         Height          =   405
         Left            =   105
         Style           =   1  'Graphical
         TabIndex        =   42
         TabStop         =   0   'False
         Top             =   6240
         Width           =   1575
      End
      Begin VB.CommandButton cmdCancel 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Exit"
         Height          =   405
         Left            =   4200
         Style           =   1  'Graphical
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   6240
         Width           =   1665
      End
      Begin VB.CommandButton cmdSave 
         BackColor       =   &H00C0C0C0&
         Caption         =   "&Save && Open Barrier"
         Default         =   -1  'True
         Height          =   405
         Left            =   1845
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   6240
         Width           =   2250
      End
      Begin VB.TextBox txtPayable 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   495
         Left            =   3855
         Locked          =   -1  'True
         TabIndex        =   34
         Top             =   4680
         Width           =   1980
      End
      Begin VB.TextBox txtFine 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   495
         Left            =   1875
         Locked          =   -1  'True
         TabIndex        =   33
         Top             =   4680
         Width           =   1980
      End
      Begin VB.TextBox txtRegularCharges 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   495
         Left            =   1875
         Locked          =   -1  'True
         TabIndex        =   32
         Top             =   3945
         Width           =   1980
      End
      Begin VB.TextBox txtTimeIn 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   780
         Left            =   4380
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   31
         Top             =   2325
         Width           =   1455
      End
      Begin VB.TextBox txtCardNo 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   3330
         Locked          =   -1  'True
         TabIndex        =   29
         Top             =   1095
         Width           =   2505
      End
      Begin VB.TextBox txtRegNo 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   765
         Left            =   1875
         Locked          =   -1  'True
         TabIndex        =   28
         Top             =   2325
         Width           =   2505
      End
      Begin VB.TextBox txtVIPName 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   3330
         Locked          =   -1  'True
         TabIndex        =   27
         Top             =   1725
         Width           =   2505
      End
      Begin VB.TextBox txtGateNo 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   1875
         Locked          =   -1  'True
         TabIndex        =   26
         Top             =   510
         Width           =   3975
      End
      Begin VB.TextBox txtRemarks 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1875
         TabIndex        =   19
         Top             =   5835
         Width           =   3975
      End
      Begin VB.TextBox txtExtraCharges 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   495
         Left            =   3855
         Locked          =   -1  'True
         TabIndex        =   18
         Top             =   3945
         Width           =   1980
      End
      Begin VB.TextBox txtTimeSpent 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   4380
         Locked          =   -1  'True
         TabIndex        =   16
         Top             =   3345
         Width           =   1455
      End
      Begin VB.TextBox txtTimeOut 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1875
         Locked          =   -1  'True
         TabIndex        =   15
         Top             =   3345
         Width           =   2505
      End
      Begin VB.TextBox txtTotalVehicles 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   1875
         Locked          =   -1  'True
         TabIndex        =   43
         Top             =   1095
         Width           =   1455
      End
      Begin VB.TextBox txtEntryNo 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   360
         Left            =   1875
         Locked          =   -1  'True
         TabIndex        =   25
         Top             =   1095
         Visible         =   0   'False
         Width           =   3975
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Desig. / Department"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   10
         Left            =   3960
         TabIndex        =   50
         Top             =   5175
         Width           =   1725
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Name / ID"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   4
         Left            =   2430
         TabIndex        =   49
         Top             =   5220
         Width           =   855
      End
      Begin MSForms.ComboBox cmbVehicleType 
         Height          =   375
         Left            =   1875
         TabIndex        =   30
         Top             =   1725
         Width           =   1455
         VariousPropertyBits=   746604575
         BackColor       =   14737632
         DisplayStyle    =   3
         Size            =   "2566;661"
         MatchEntry      =   1
         ShowDropButtonWhen=   2
         FontName        =   "Tahoma"
         FontHeight      =   165
         FontCharSet     =   0
         FontPitchAndFamily=   2
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Payable"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   25
         Left            =   4290
         TabIndex        =   24
         Top             =   4455
         Width           =   1155
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Remarks :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   24
         Left            =   960
         TabIndex        =   23
         Top             =   5910
         Width           =   855
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Lost Card Charges"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   23
         Left            =   2070
         TabIndex        =   22
         Top             =   4455
         Width           =   1530
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Extra Charges"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   22
         Left            =   4170
         TabIndex        =   21
         Top             =   3720
         Width           =   1185
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Regular Charges"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   21
         Left            =   2115
         TabIndex        =   20
         Top             =   3705
         Width           =   1395
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Time Spent"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   1
         Left            =   4560
         TabIndex        =   17
         Top             =   3090
         Width           =   960
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Exit Date/Time"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   0
         Left            =   2280
         TabIndex        =   14
         Top             =   3105
         Width           =   1275
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Gate Number :"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   20
         Left            =   255
         TabIndex        =   13
         Top             =   525
         Width           =   1200
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total Vehicles"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   19
         Left            =   1980
         TabIndex        =   12
         Top             =   885
         Width           =   1170
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Card Number"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   18
         Left            =   3975
         TabIndex        =   11
         Top             =   885
         Width           =   1095
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Vehicle Type"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   17
         Left            =   1980
         TabIndex        =   10
         Top             =   1485
         Width           =   1065
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Number Plate"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   16
         Left            =   2040
         TabIndex        =   9
         Top             =   2115
         Width           =   1140
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Entry Date/Time"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   15
         Left            =   4350
         TabIndex        =   8
         Top             =   2115
         Width           =   1410
      End
      Begin VB.Label lbls 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "VIP Name"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Index           =   14
         Left            =   3975
         TabIndex        =   7
         Top             =   1515
         Width           =   810
      End
      Begin VB.Label lbls 
         Alignment       =   2  'Center
         BackColor       =   &H00FFC0C0&
         Caption         =   "Exit Information"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   13
         Left            =   0
         TabIndex        =   6
         Top             =   105
         Width           =   6135
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Height          =   2865
      Left            =   75
      TabIndex        =   2
      Top             =   6765
      Width           =   16275
      Begin VB.CheckBox chkOut 
         BackColor       =   &H00FFC0C0&
         Caption         =   "Print Receipt Mode"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   990
         TabIndex        =   46
         Top             =   135
         Width           =   2160
      End
      Begin VB.TextBox txtSearch 
         Alignment       =   2  'Center
         ForeColor       =   &H00C0C0C0&
         Height          =   285
         Left            =   11415
         TabIndex        =   45
         Tag             =   "Enter Reg. No. to Search"
         Text            =   "Enter Reg. No. to Search"
         Top             =   105
         Width           =   2145
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "Search"
         Height          =   255
         Left            =   13620
         TabIndex        =   44
         Top             =   120
         Width           =   900
      End
      Begin MSComctlLib.ListView LV 
         Height          =   2415
         Left            =   15
         TabIndex        =   3
         Top             =   420
         Width           =   16230
         _ExtentX        =   28628
         _ExtentY        =   4260
         View            =   3
         LabelEdit       =   1
         LabelWrap       =   -1  'True
         HideSelection   =   0   'False
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   16777215
         Appearance      =   0
         NumItems        =   9
         BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            Text            =   "Sr #"
            Object.Width           =   1147
         EndProperty
         BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   1
            Text            =   "User Name"
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   2
            Text            =   "Gate No."
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(4) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   3
            Text            =   "Card No."
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(5) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   4
            Text            =   "Vehicle Plate No."
            Object.Width           =   2117
         EndProperty
         BeginProperty ColumnHeader(6) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   5
            Text            =   "Vehicle Type"
            Object.Width           =   2469
         EndProperty
         BeginProperty ColumnHeader(7) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   6
            Text            =   "Entry Time"
            Object.Width           =   2822
         EndProperty
         BeginProperty ColumnHeader(8) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   7
            Text            =   "VIP / Driver Name"
            Object.Width           =   2540
         EndProperty
         BeginProperty ColumnHeader(9) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
            SubItemIndex    =   8
            Text            =   "Emp ID / Name"
            Object.Width           =   2540
         EndProperty
      End
      Begin VB.Label lbls 
         Alignment       =   2  'Center
         BackColor       =   &H00FFC0C0&
         Caption         =   "Vehicles in Parking Lot"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   12
         Left            =   0
         TabIndex        =   4
         Top             =   105
         Width           =   16245
      End
   End
End
Attribute VB_Name = "frmOut_Entry"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim bLostCard As Boolean, bEscapedVehicle As Boolean
Dim bPrivate_Taxi As Boolean

Private Sub chkOut_Click()
    
    Call FillList
    
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdGetCardNo_Click()
    Call GetCardNo
End Sub

Private Sub cmdGetPicture_Click()
    Call GetPicture
End Sub

Private Sub cmdLostCard_Click()
    
    Call ShowForCardLost("")
    
End Sub

Private Sub cmdSave_Click()
    
    On Error GoTo err
    
    If txtCardNo = "" Or Val(txtCardNo) = 0 Then
        MsgBox "No Card No.", vbInformation
        Exit Sub
    End If
    'Now add check if charges are there then without save charges
    Dim strVehicleType As String, lRegular_Charges As Long, lLostCard_Charges As Long
    strVehicleType = cmbVehicleType.Text
    lRegular_Charges = GetSingleLongValue("FlatRate", "Charges", " WHERE VehicleType='" & strVehicleType & "'")
    
    If lRegular_Charges > 0 And Val(txtRegularCharges) = 0 Then
        MsgBox "Can't Process this entry with Zero charges.", vbCritical
        Exit Sub
    End If
    
    If bLostCard Then
        'lLostCard_Charges = GetSingleLongValue("FlatRate", "Charges", " WHERE VehicleType='" & strVehicleType & "'")
        lLostCard_Charges = GetSingleLongValue("LostCardRate", "Charges", " WHERE VehicleType='" & strVehicleType & "'")
        If lLostCard_Charges > 0 And Val(txtFine) = 0 Then
            MsgBox "Can't Process this entry with Zero lost card charges.", vbCritical
            Exit Sub
        End If
    End If
    
'    If txtRegNo = "" Then
'        MsgBox "Please Enter Vehicle Registration No.", vbInformation
'        Exit Sub
'    End If
    
'    If (Img1.Picture = 0 Or Trim(Img1.Tag) = "") Then
'        MsgBox "Please Select Picture.", vbInformation
'        Exit Sub
'    End If
    
    Dim ServerDT As Date, lEntryID As Long
    ServerDT = GetServerDate(True)
    
    lEntryID = Val(txtCardNo.Tag)
    Dim dSTax_Per As Double, dSTax_Amt As Double, dSTaxRate As Double, dBaseValue As Double
    Dim dAmount_For_STax As Double
    dAmount_For_STax = Val(txtPayable) - Val(txtFine)
    dSTax_Per = Val(getGeneralDataValue("Sales_Tax_Rate"))
    dSTaxRate = 1 + (dSTax_Per / 100)
    dBaseValue = dAmount_For_STax / dSTaxRate
    dSTax_Amt = dAmount_For_STax - dBaseValue
    
    con.Execute "UPDATE Parking_Entry SET ExitDone=1,Out_UserName='" & CurrentUserName & "',Out_MachineName='" & strComputerName & _
     "',Out_DT='" & format(ServerDT, "dd-MMM-yyyy") & "',Out_Time='" & format(ServerDT, "HH:nn") & "',Out_DTEntry=getDate(),RegularCharges=" & _
     Val(txtRegularCharges) & ",ExtraCharges=" & Val(txtExtraCharges) & ",Fine=" & Val(txtFine) & ",Fine_Remarks='" & _
     txtRemarks & "',Sales_Tax_Percentage=" & dSTax_Per & ",Sales_Tax_Amt=" & dSTax_Amt & ",Card_Lost=" & Abs(bLostCard) & _
     ",EscapedVehicle=" & Abs(bEscapedVehicle) & ",Payment_Type=" & chkDigitalPayment.Value & " WHERE EntryID=" & lEntryID
    
    If Img1.Picture <> 0 And Trim(Img1.Tag) <> "" Then
        FileCopy Img1.Tag, App.Path & "\Pictures_Folder\" & lEntryID & "_Out.jpg"
    End If
'    Dim Rec As New ADODB.Recordset
'    Dim rsPic As New ADODB.Stream
'
'    Rec.Open "SELECT EntryID,Out_VehicleImg FROM Parking_Entry WHERE EntryID=" & lEntryID, con, adOpenStatic, adLockOptimistic
'    If Img1.Picture <> 0 And Trim(Img1.Tag) <> "" Then
'      'Save Picture
'        rsPic.Open
'        rsPic.type = adTypeBinary
'        rsPic.LoadFromFile Img1.Tag
'        Rec.Fields(1) = rsPic.Read
'        rsPic.Close
'    End If
'    Rec.Update
'    Rec.Close
'    Set Rec = Nothing
'    Set rsPic = Nothing
    
    Call OpenBarrier(strXPass_IP_Address)
    'Call PrintParkingSlip(lEntryID, True)
    
    txtCardNo = ""
    txtCardNo.Tag = ""
    txtCardCustomID = ""
    cmbVehicleType.ListIndex = -1
    txtRegNo = ""
    Img1.Picture = LoadPicture("")
    Img2.Picture = LoadPicture("")
    Img2.Tag = ""
    txtTimeIn = ""
    txtTimeOut = ""
    txtTimeSpent = ""
    txtRegularCharges = ""
    txtExtraCharges = ""
    txtFine = ""
    txtRemarks = ""
    bLostCard = False
    bEscapedVehicle = False
    chkDigitalPayment.Value = vbUnchecked
    bPrivate_Taxi = False
    
    If iFDU_PortNo > 0 Then
        Dim strMsg As String
        strMsg = "THANK YOU !!!"
        strMsg = strMsg & VBA.String((16 - Len(strMsg)) / 2, " ")
        strMsg = "H,1,3," & strMsg & vbCr
            
        Call Display_Message(MSComm1, iFDU_PortNo, strMsg)
    End If
    Call FillList

    If myTMR.Enabled = False Then myTMR.Enabled = True
    
    Call EnableOpenBarrierButton
    
    Exit Sub
err:
    MsgBox err.Description
    
End Sub

Private Sub GetPicture()
    
    On Error GoTo err
    If strCamera_IP_Address = "" Then Exit Sub
    Dim tData() As Byte
    Dim iFile As Integer
    Dim sURL As String
    Dim strFileName As String, strFilePath As String
    
    'sURL = "http://" & strDVR_IP_Address & "/cgi-bin/snapshot.cgi?chn=" & lDVR_Channel & "&u=admin&p=&q=0&d=1&rand0.657654332&r=32"
    sURL = "http://" & strCamera_UserName & ":" & strCamera_Password & "@" & strCamera_IP_Address & "/Streaming/channels/1/picture"
    
    iFile = FreeFile
    tData = ctlInet.OpenURL(sURL, icByteArray)
    Dim DTNow As Date
    DTNow = GetServerDate(True)
    strFileName = strComputerName & format(DTNow, "ddMMyyHHnn")
    strFilePath = "C:\AWM\" & strFileName & ".jpg"
    Open strFilePath For Binary As iFile
    Put #iFile, , tData()
    Close iFile
    
    On Error Resume Next
    Img1.Picture = LoadPicture(strFilePath)
    If err.Number = 53 Then 'File Not Found
        On Error GoTo 0
        Exit Sub
    End If
    Img1.Tag = strFilePath
        
    Exit Sub
err:
    MsgBox err.Description & vbNewLine & "Module:GetPicture", vbInformation
End Sub

Private Function GetCardNo() As Boolean

    'Get Card No.
    Dim bGotCardNo As Boolean
    Dim lHandle As Long
    lHandle = OpenConnectionToXPass(strXPass_IP_Address)
    Dim logRecord(32767) As BSLogRecord, NoOfLog As Long, lResult As Long, lCount As Long
    lResult = BS_ReadLogCache(lHandle, NoOfLog, logRecord(0))
    Dim i As Integer, lUserID As Long, lCardNo As Long, bNotEntrered As Boolean
    bNotEntrered = False
    For i = NoOfLog - 1 To 0 Step -1
        If logRecord(i).event = 39 Then 'User Access-Card read..
            lUserID = logRecord(i).UserID
            lCardNo = GetSingleLongValue("CardNo", "EnrolledCards", " WHERE EntryID=" & lUserID)
            
            'First need to check if it's Barrier opening card.
            lCount = GetSingleLongValue("COUNT(*)", "EnrolledCards", " WHERE CardNo=" & lCardNo & " AND VehicleType='" & strVehicle_Type_Barrier & "'")
            If lCount > 0 Then
                'This Card is only used for Barrier opening in case when Barrier doesn't open.
                'Now Only need to link this card used with the last entry from this station
                'And Open Barrier
                Dim lPE_EntryID As Long, lPE_BO_EntryID As Long
                lPE_EntryID = GetSingleLongValue("TOP 1 EntryID", "Parking_Entry", " WHERE Out_MachineName='" & strComputerName & "' AND Out_UserName='" & CurrentUserName & "' ORDER BY Out_DTEntry DESC")
                con.Execute "INSERT INTO Parking_Entry_Barrier_Open(PE_RefID,Entry_Type) VALUES(" & lPE_EntryID & ",1)"
                
                lPE_BO_EntryID = GetSingleLongValue("MAX(EntryID)", "Parking_Entry_Barrier_Open", " WHERE PE_RefID=" & lPE_EntryID)
                
                Call GetPicture
                If Img1.Picture <> 0 And Trim(Img1.Tag) <> "" Then
                    FileCopy Img1.Tag, App.Path & "\Pictures_Folder\BS\" & lPE_BO_EntryID & "_Out.jpg"
                End If
                
                Call OpenBarrier(strXPass_IP_Address)
                Call BS_CloseSocket(lHandle)
                                
                MsgBox "Barrier Stuck card is swiped successfully.", vbInformation
                
                Exit Function
            End If
            
            lCount = GetSingleLongValue("COUNT(*)", "Parking_Entry", " WHERE CardNo=" & lCardNo & " AND ExitDone=0")
            If lCount = 0 Then
                MsgBox "Not Entered.", vbInformation
                bNotEntrered = True
                Exit For
            End If
            txtCardNo = lCardNo
            txtCardCustomID = GetSingleLongValue("CardCustomID", "EnrolledCards", " WHERE EntryID=" & lUserID)
            bLostCard = False
            bEscapedVehicle = False
            '////////////////////////////////////////////
            lCount = GetSingleLongValue("COUNT(*)", "Private_Taxi_Drivers", " WHERE Card_No=" & lCardNo)
            bPrivate_Taxi = False
            If lCount > 0 Then  'Private Taxi
                bPrivate_Taxi = True
'                If myTMR.Enabled Then
'                    If bOptimisticCapturing = False Then
'                        myTMR.Enabled = False
'                    End If
'                End If
'                Call BS_CloseSocket(lHandle)
'                Dim f As New frmPrivateTaxiDriver_In_Entry
'                Load f
'                Call GetPicture
'                Dim strRegNo As String
'                If f.ShowMe(lCardNo) Then
'                    Call Saved(strRegNo, lCardNo, lCardCustomID, "", Val(txtEntryNo))
'                End If
'                Exit Function
            End If
            '////////////////////////////////////////////
            If myTMR.Enabled Then
                If bOptimisticCapturing = False Then
                    myTMR.Enabled = False
                End If
            End If
            bGotCardNo = True
            Exit For
        End If
    Next
    
    Call BS_CloseSocket(lHandle)
    
    If bGotCardNo Then
        Call ShowData
    End If
    
End Function

Private Sub Form_Load()

    If Command$ = "FromVBIDE" Then
        myTMR.Enabled = False
    End If
    
    txtGateNo = strComputerName
    Call FillList
End Sub

Private Sub LV_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Button <> 2 Then Exit Sub
    If LV.ListItems.count = 0 Then Exit Sub
    
    Dim strReturn As String
    
    If chkOut.Value = vbUnchecked Then
        strReturn = ShowPopUpMenu1("Card Lost")
    Else
        strReturn = ShowPopUpMenu1("Print Receipt", "Print Receipt (Direct)")
    End If
    
    
    If strReturn = "Print Receipt" Then
        Call PrintParkingSlip(Val(LV.SelectedItem.Tag), False)
    ElseIf strReturn = "Print Receipt (Direct)" Then
        Call PrintParkingSlip(Val(LV.SelectedItem.Tag), True)
    ElseIf strReturn = "Card Lost" Then
        Call ShowForCardLost(LV.SelectedItem.SubItems(3))
    End If
    
End Sub

Private Sub myTMR_Timer()
    If GetCardNo Then
        If bOptimisticCapturing = False Then
            myTMR.Enabled = False
        End If
    End If
End Sub

Private Sub txtExtraCharges_Change()
    Call CalculateTotalPayable
End Sub

Private Sub txtFine_Change()
    Call CalculateTotalPayable
End Sub

Private Sub txtRegularCharges_Change()
    Call CalculateTotalPayable
End Sub

Private Sub CalculateTotalPayable()
    txtPayable = Val(txtRegularCharges) + Val(txtExtraCharges) + Val(txtFine)
End Sub

Private Sub ShowData()
    
    Dim lHrs As Long, lMins As Long, dHrs As Double
    Dim rs As New ADODB.Recordset
    Dim lExtraHrsMultiplier As Long, lFulldayMultiplier As Long, lExtraCharges As Long
    Dim rsCD As New ADODB.Recordset
    With rs
        .Open "SELECT * FROM Parking_Entry WHERE CardNo=" & Val(txtCardNo) & " AND ExitDone=0", con, adOpenForwardOnly, adLockReadOnly
        
        If .EOF = False Then
            txtEntryNo = Val(!EntryNo & "") '& "'"
            txtCardNo.Tag = Val(!EntryID & "")
            txtRegNo = !Vehicle_Reg_No & ""
            txtExtraCharges = ""
            txtRegularCharges = ""
            txtFine = ""
            txtRemarks = ""
            txtPayable = ""
            cmbVehicleType.Text = GetSingleStringValue("VehicleType", "EnrolledCards", " WHERE CardNo=" & Val(txtCardNo))
'            If Not IsNull(!Vehicle_Img) Then
'                Set Img2.DataSource = rs
'                Img2.DataField = "Vehicle_Img"
'            Else
'                Img2.Picture = LoadPicture("")
'            End If
            On Error Resume Next
            Img2.Picture = LoadPicture(App.Path & "\Pictures_Folder\" & Val(!EntryID & "") & "_In.jpg")
            On Error GoTo 0
            
            txtTimeIn = format(!DTEntry, "dd-MMM-yyyy HH:nn")
            Dim DTNow As Date
            DTNow = GetServerDate(True)
            txtTimeOut = format(DTNow, "dd-MMM-yyyy HH:nn")
            'lHrs = DateDiff("H", txtTimeIn, txtTimeOut)
            lMins = DateDiff("n", !DTEntry, DTNow)
            dHrs = (lMins / 60)
            lHrs = Floor(dHrs)
            If lHrs = 0 Then lHrs = 1
            
            'lHrs = DateDiff("H", !DTEntry, Now)
            'txtTimeSpent = lHrs & " Hours"
            txtTimeSpent = getHrsMin(dHrs)
            
            txtVIPName = !VIP_Name & ""
            With rsCD
                .Open "SELECT * FROM EnrolledCards WHERE CardNo=" & Val(txtCardNo), con, adOpenForwardOnly, adLockReadOnly
                If .EOF = False Then
                    txtEmp = !EmpId & "/" & !EmpName & ""
                    txtDesignation = !Designation & "/" & !department & ""
                End If
                .Close
            End With
        Else
            txtCardNo.Tag = ""
        End If
        .Close
    End With
    
    bPrivate_Taxi = (GetSingleLongValue("COUNT(*)", "Private_Taxi_Drivers", " WHERE Card_No=" & Val(txtCardNo)) > 0)
    
        If bPrivate_Taxi Then
            Dim lPT_Billing_Hrs As Long, lPT_Rate As Long, lPT_Charges As Long, lMultiplier As Long
            lPT_Billing_Hrs = Val(getGeneralDataValue("PT_Billing_Hours"))
            lPT_Rate = Val(getGeneralDataValue("PT_Rate"))
            If lHrs >= lPT_Billing_Hrs Then
                lMultiplier = Floor(lHrs / 12)
                lPT_Charges = lMultiplier * lPT_Rate
                txtRegularCharges = lPT_Charges
                txtExtraCharges = ""
            Else
                txtRegularCharges = ""
                txtExtraCharges = ""
            End If
        Else
            With rs
                .Open "SELECT * FROM Charges WHERE VehicleType='" & cmbVehicleType.Text & "'", con, adOpenForwardOnly, adLockReadOnly
        
                If .EOF = False Then
                    txtRegularCharges = Val(!FlatRate & "")
                
                    If lHrs >= 24 Then  'Full Day Rate Applicable
                        lFulldayMultiplier = (lHrs \ 24)
                        lExtraCharges = Val(!FullDayRate & "") * lFulldayMultiplier
                        lHrs = lHrs - (24 * lFulldayMultiplier)
                        If lHrs <= 0 Then lHrs = 1
                    End If
                
                    If lHrs >= Val(!FlatHrs & "") Then
                        If Val(!FlatHrs & "") = 0 Then
                            lExtraHrsMultiplier = 0
                        Else
                            lExtraHrsMultiplier = (lHrs \ Val(!FlatHrs & ""))
                        End If
                        lExtraCharges = lExtraCharges + (Val(!ExtraRate & "") * lExtraHrsMultiplier)
                        
                    End If
                If bLostCard Then
                    txtFine = Val(!LostCardRate & "")
                End If
                txtExtraCharges = lExtraCharges
            End If
            .Close
        End With
    End If
    Call GetPicture
    
    If iFDU_PortNo > 0 Then
        Dim strMsg As String
        strMsg = "RS. " & Val(txtPayable)
        strMsg = strMsg & VBA.String((16 - Len(strMsg)) / 2, " ")
        strMsg = "H,1,3," & strMsg & vbCr
        
        Call Display_Message(MSComm1, iFDU_PortNo, strMsg)
    End If
    
End Sub

Public Sub ShowMe(lCardNo As Long, Optional bShowMe As Boolean = True)

    txtCardNo = lCardNo
    txtCardCustomID = GetSingleLongValue("CardCustomID", "EnrolledCards", " WHERE CardNo=" & lCardNo)
    bLostCard = True
    
    If myTMR.Enabled Then myTMR.Enabled = False
    
    Call ShowData
    If bShowMe Then
        Me.Show 1
    End If
    
End Sub

Private Sub FillList()

    Dim rs As New ADODB.Recordset
    Dim ITM As ListItem
    With rs
        If chkOut.Value = vbUnchecked Then
            .Open "SELECT * FROM VParking_Entry_WOImages WHERE ExitDone=0 AND Domestic=" & Abs(bDomestic) & " ORDER BY DTEntry DESC", con, adOpenForwardOnly, adLockReadOnly
        Else
            .Open "SELECT TOP 100 * FROM VParking_Entry_WOImages WHERE ExitDone=1 AND Out_MachineName='" & strComputerName & "' AND Domestic=" & Abs(bDomestic) & " ORDER BY Out_DTEntry DESC", con, adOpenForwardOnly, adLockReadOnly
        End If
        LV.ListItems.Clear
        Do Until .EOF
            Set ITM = LV.ListItems.add(, , LV.ListItems.count + 1)
            ITM.Tag = Val(!EntryID & "")
            ITM.ListSubItems.add , , !username & ""
            ITM.ListSubItems.add , , !MachineName & ""
            ITM.ListSubItems.add , , !CardNo & ""
            ITM.ListSubItems.add , , !Vehicle_Reg_No & ""
            ITM.ListSubItems.add , , !VehicleType & ""
            ITM.ListSubItems.add , , format(!DTEntry, "dd-MMM-yyyy HH:nn")
            ITM.ListSubItems.add , , !VIP_Name & ""
            ITM.ListSubItems.add , , !EmpName & "/" & !EmpId & ""
            .MoveNEXT
        Loop
        .Close
    End With
    Set rs = Nothing
    txtTotalVehicles.Text = LV.ListItems.count
    
End Sub

Private Sub txtSearch_GotFocus()
    If txtSearch.Text = txtSearch.Tag Then
        txtSearch.ForeColor = vbBlack
        txtSearch = ""
    End If
End Sub

Private Sub txtSearch_LostFocus()
    If txtSearch.Text = "" Then
        txtSearch.ForeColor = &HC0C0C0
        txtSearch = "Enter Reg. No. to Search"
    End If
End Sub

Private Sub cmdSearch_Click()

    Dim i As Integer
    For i = 1 To LV.ListItems.count
        If LCase(LV.ListItems(i).SubItems(4)) Like "*" & LCase(txtSearch) & "*" Then
            LV.ListItems(i).Selected = True
            LV.SelectedItem.EnsureVisible
            LV.SetFocus
            Exit Sub
        End If
    Next

End Sub


Private Sub ShowForCardLost(p_strCardNo As String)

    myTMR.Enabled = False
    
    Dim strCardNo As String, lCardNo As Long
    Dim f As New frmGetLostCardDetails
    'Dim f As New frmGetSingleComboValue
    Load f
    f.cmbCombo.AddVals con, "Vehicle_Reg_No", "Parking_Entry", "CardNo", " WHERE ExitDone=0"
    
    If p_strCardNo <> "" Then
        f.cmbCombo.ID = p_strCardNo
    End If
    
    If f.getValues(strCardNo, bEscapedVehicle, "Reg. No.", "Reg. No.") = False Then
        myTMR.Enabled = True
        Exit Sub
    End If
    
    lCardNo = Val(strCardNo)
    
    Call ShowMe(lCardNo, False)
    
End Sub

