VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Frmquiosques 
   Caption         =   "Reserva de quiosques"
   ClientHeight    =   7500
   ClientLeft      =   5385
   ClientTop       =   765
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   7500
   ScaleWidth      =   6585
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H80000008&
      Height          =   10860
      Left            =   0
      ScaleHeight     =   10830
      ScaleWidth      =   20490
      TabIndex        =   26
      Top             =   0
      Visible         =   0   'False
      Width           =   20520
      Begin VB.TextBox txtnomess 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   14970
         TabIndex        =   90
         Top             =   6720
         Width           =   3900
      End
      Begin VB.TextBox txtcodsocss 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   14115
         TabIndex        =   89
         Top             =   6720
         Width           =   795
      End
      Begin VB.TextBox txtsalaosocial 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   13710
         TabIndex        =   88
         Text            =   "SS"
         Top             =   6720
         Width           =   345
      End
      Begin VB.TextBox txtchugr 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   13710
         TabIndex        =   85
         Text            =   "CG"
         Top             =   4950
         Width           =   345
      End
      Begin VB.TextBox txtcodsoccg 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   14115
         TabIndex        =   84
         Top             =   4950
         Width           =   795
      End
      Begin VB.TextBox txtnomecg 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   14970
         TabIndex        =   83
         Top             =   4950
         Width           =   3900
      End
      Begin VB.TextBox txtnomet 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   14970
         TabIndex        =   79
         Top             =   3180
         Width           =   3900
      End
      Begin VB.TextBox txtcodsoct 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   14115
         TabIndex        =   78
         Top             =   3180
         Width           =   795
      End
      Begin VB.TextBox txttenis 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   13710
         TabIndex        =   77
         Text            =   "T"
         Top             =   3180
         Width           =   345
      End
      Begin VB.TextBox txtq13 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   13725
         TabIndex        =   65
         Text            =   "13"
         Top             =   1410
         Width           =   345
      End
      Begin VB.TextBox txtcodsoc13 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   14130
         TabIndex        =   64
         Top             =   1410
         Width           =   795
      End
      Begin VB.TextBox txtnome13 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   14985
         TabIndex        =   63
         Top             =   1410
         Width           =   3900
      End
      Begin VB.TextBox txtq7 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6960
         TabIndex        =   62
         Text            =   "7"
         Top             =   1425
         Width           =   345
      End
      Begin VB.TextBox txtcodsoc7 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   7365
         TabIndex        =   61
         Top             =   1425
         Width           =   795
      End
      Begin VB.TextBox txtnome7 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8220
         TabIndex        =   60
         Top             =   1425
         Width           =   3900
      End
      Begin VB.TextBox txtq8 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6960
         TabIndex        =   59
         Text            =   "8"
         Top             =   3195
         Width           =   345
      End
      Begin VB.TextBox txtcodsoc8 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   7365
         TabIndex        =   58
         Top             =   3195
         Width           =   795
      End
      Begin VB.TextBox txtnome8 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8220
         TabIndex        =   57
         Top             =   3195
         Width           =   3900
      End
      Begin VB.TextBox txtq9 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6960
         TabIndex        =   56
         Text            =   "9"
         Top             =   4965
         Width           =   345
      End
      Begin VB.TextBox txtcodsoc9 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   7365
         TabIndex        =   55
         Top             =   4965
         Width           =   795
      End
      Begin VB.TextBox txtnome9 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8220
         TabIndex        =   54
         Top             =   4965
         Width           =   3900
      End
      Begin VB.TextBox txtq10 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6960
         TabIndex        =   53
         Text            =   "10"
         Top             =   6735
         Width           =   345
      End
      Begin VB.TextBox txtcodsoc10 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   7365
         TabIndex        =   52
         Top             =   6735
         Width           =   795
      End
      Begin VB.TextBox txtnome10 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8220
         TabIndex        =   51
         Top             =   6735
         Width           =   3900
      End
      Begin VB.TextBox txtq11 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6960
         TabIndex        =   50
         Text            =   "11"
         Top             =   8505
         Width           =   345
      End
      Begin VB.TextBox txtcodsoc11 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   7365
         TabIndex        =   49
         Top             =   8505
         Width           =   795
      End
      Begin VB.TextBox txtnome11 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8220
         TabIndex        =   48
         Top             =   8505
         Width           =   3900
      End
      Begin VB.TextBox txtq12 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   6960
         TabIndex        =   47
         Text            =   "12"
         Top             =   10275
         Width           =   345
      End
      Begin VB.TextBox txtcodsoc12 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   7365
         TabIndex        =   46
         Top             =   10275
         Width           =   795
      End
      Begin VB.TextBox txtnome12 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   8220
         TabIndex        =   45
         Top             =   10275
         Width           =   3900
      End
      Begin VB.TextBox txtnome6 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1395
         TabIndex        =   44
         Top             =   10275
         Width           =   3900
      End
      Begin VB.TextBox txtcodsoc6 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   540
         TabIndex        =   43
         Top             =   10275
         Width           =   795
      End
      Begin VB.TextBox txtq6 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   135
         TabIndex        =   42
         Text            =   "6"
         Top             =   10275
         Width           =   345
      End
      Begin VB.TextBox txtnome5 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1395
         TabIndex        =   41
         Top             =   8505
         Width           =   3900
      End
      Begin VB.TextBox txtcodsoc5 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   540
         TabIndex        =   40
         Top             =   8505
         Width           =   795
      End
      Begin VB.TextBox txtq5 
         Alignment       =   1  'Right Justify
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   135
         TabIndex        =   39
         Text            =   "5"
         Top             =   8505
         Width           =   345
      End
      Begin VB.TextBox txtnome4 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1395
         TabIndex        =   38
         Top             =   6735
         Width           =   3900
      End
      Begin VB.TextBox txtcodsoc4 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   540
         TabIndex        =   37
         Top             =   6735
         Width           =   795
      End
      Begin VB.TextBox txtq4 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   135
         TabIndex        =   36
         Text            =   "4"
         Top             =   6735
         Width           =   345
      End
      Begin VB.TextBox txtnome3 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1395
         TabIndex        =   35
         Top             =   4965
         Width           =   3900
      End
      Begin VB.TextBox txtcodsoc3 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   540
         TabIndex        =   34
         Top             =   4965
         Width           =   795
      End
      Begin VB.TextBox txtq3 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   135
         TabIndex        =   33
         Text            =   "3"
         Top             =   4965
         Width           =   345
      End
      Begin VB.TextBox txtnome2 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1395
         TabIndex        =   32
         Top             =   3195
         Width           =   3900
      End
      Begin VB.TextBox txtcodsoc2 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   540
         TabIndex        =   31
         Top             =   3195
         Width           =   795
      End
      Begin VB.TextBox txtq2 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   135
         TabIndex        =   30
         Text            =   "2"
         Top             =   3195
         Width           =   345
      End
      Begin VB.TextBox txtnome1 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   1395
         TabIndex        =   29
         Top             =   1425
         Width           =   3900
      End
      Begin VB.TextBox txtcodsoc1 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   540
         TabIndex        =   28
         Top             =   1425
         Width           =   795
      End
      Begin VB.TextBox txtq1 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   135
         TabIndex        =   27
         Text            =   "1"
         Top             =   1425
         Width           =   345
      End
      Begin lvButton.lvButtons_H cmdfechaquiosques 
         Height          =   690
         Left            =   15855
         TabIndex        =   75
         Top             =   7815
         Width           =   2190
         _ExtentX        =   3863
         _ExtentY        =   1217
         Caption         =   "&Fechar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cFore           =   0
         cFHover         =   0
         cBhover         =   8454143
         LockHover       =   3
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   16777215
      End
      Begin VB.Image Image18 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   18960
         Stretch         =   -1  'True
         Top             =   5370
         Width           =   1485
      End
      Begin VB.Image Image17 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   18960
         Stretch         =   -1  'True
         Top             =   3600
         Width           =   1485
      End
      Begin VB.Image Image16 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   18960
         Stretch         =   -1  'True
         Top             =   1830
         Width           =   1485
      End
      Begin VB.Label Label11 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Quiosques"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   13755
         TabIndex        =   71
         Top             =   435
         Width           =   900
      End
      Begin VB.Line Line6 
         BorderWidth     =   2
         X1              =   14065
         X2              =   13965
         Y1              =   1140
         Y2              =   1340
      End
      Begin VB.Line Line5 
         BorderWidth     =   2
         X1              =   13845
         X2              =   13945
         Y1              =   1140
         Y2              =   1340
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "|| || ||"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   585
         Left            =   13920
         TabIndex        =   70
         Top             =   675
         Width           =   165
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Quiosques"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   6945
         TabIndex        =   69
         Top             =   435
         Width           =   900
      End
      Begin VB.Line Line4 
         BorderWidth     =   2
         X1              =   7255
         X2              =   7155
         Y1              =   1140
         Y2              =   1340
      End
      Begin VB.Line Line3 
         BorderWidth     =   2
         X1              =   7035
         X2              =   7135
         Y1              =   1140
         Y2              =   1340
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "|| || ||"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   585
         Left            =   7110
         TabIndex        =   68
         Top             =   675
         Width           =   165
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Quiosques"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   195
         Left            =   90
         TabIndex        =   67
         Top             =   435
         Width           =   900
      End
      Begin VB.Line Line2 
         BorderWidth     =   2
         X1              =   385
         X2              =   285
         Y1              =   1140
         Y2              =   1340
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   165
         X2              =   265
         Y1              =   1140
         Y2              =   1340
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "|| || ||"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   585
         Left            =   240
         TabIndex        =   66
         Top             =   675
         Width           =   165
         WordWrap        =   -1  'True
      End
      Begin VB.Image Image15 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   18960
         Stretch         =   -1  'True
         Top             =   60
         Width           =   1485
      End
      Begin VB.Image Image14 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   12225
         Stretch         =   -1  'True
         Top             =   75
         Width           =   1485
      End
      Begin VB.Image Image13 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   12210
         Stretch         =   -1  'True
         Top             =   1845
         Width           =   1485
      End
      Begin VB.Image Image12 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   12210
         Stretch         =   -1  'True
         Top             =   3615
         Width           =   1485
      End
      Begin VB.Image Image11 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   12210
         Stretch         =   -1  'True
         Top             =   5385
         Width           =   1485
      End
      Begin VB.Image Image10 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   12210
         Stretch         =   -1  'True
         Top             =   7155
         Width           =   1485
      End
      Begin VB.Image Image9 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   12210
         Stretch         =   -1  'True
         Top             =   8925
         Width           =   1485
      End
      Begin VB.Image Image8 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   5385
         Stretch         =   -1  'True
         Top             =   8925
         Width           =   1485
      End
      Begin VB.Image Image7 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   5385
         Stretch         =   -1  'True
         Top             =   7155
         Width           =   1485
      End
      Begin VB.Image Image6 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   5385
         Stretch         =   -1  'True
         Top             =   5385
         Width           =   1485
      End
      Begin VB.Image Image5 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   5385
         Stretch         =   -1  'True
         Top             =   3615
         Width           =   1485
      End
      Begin VB.Image Image4 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   5385
         Stretch         =   -1  'True
         Top             =   1845
         Width           =   1485
      End
      Begin VB.Image Image3 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1710
         Left            =   5385
         Stretch         =   -1  'True
         Top             =   75
         Width           =   1485
      End
   End
   Begin MSDataGridLib.DataGrid dbgridvisitaquiosque 
      Height          =   3825
      Left            =   8430
      TabIndex        =   103
      Top             =   4440
      Visible         =   0   'False
      Width           =   7875
      _ExtentX        =   13891
      _ExtentY        =   6747
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "TABELA DE VISITANTES NO QUIOSQUE"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codvisita"
         Caption         =   "Nº VISITANTE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "nomevisita"
         Caption         =   "NOME"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         AllowFocus      =   0   'False
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1409,953
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5279,812
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgridvisitante 
      Height          =   3825
      Left            =   8430
      TabIndex        =   102
      Top             =   4440
      Visible         =   0   'False
      Width           =   7875
      _ExtentX        =   13891
      _ExtentY        =   6747
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "TABELA DE VISITANTES"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codvis"
         Caption         =   "Nº VISITANTE"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "nome"
         Caption         =   "NOME"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         AllowFocus      =   0   'False
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1409,953
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5279,812
         EndProperty
      EndProperty
   End
   Begin VB.Frame Framequiosquesvis 
      Caption         =   "Cadastro de reserva de quiosque - Visitantes"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   8430
      TabIndex        =   91
      Top             =   2775
      Visible         =   0   'False
      Width           =   5910
      Begin VB.TextBox txtnquiosquevis 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00A05E03&
         Height          =   300
         Left            =   240
         TabIndex        =   95
         Top             =   540
         Width           =   780
      End
      Begin VB.TextBox txtvis 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00A05E03&
         Height          =   300
         Left            =   1275
         MaxLength       =   40
         TabIndex        =   92
         Top             =   1275
         Width           =   4365
      End
      Begin MSMask.MaskEdBox msknumvis 
         Height          =   300
         Left            =   210
         TabIndex        =   93
         Top             =   1275
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         ForeColor       =   10509827
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox mskdatavis 
         Height          =   300
         Left            =   1155
         TabIndex        =   94
         Top             =   540
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         ForeColor       =   10509827
         Enabled         =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##/##/####"
         PromptChar      =   " "
      End
      Begin lvButton.lvButtons_H cmdsalvarvis 
         Height          =   690
         Left            =   150
         TabIndex        =   96
         Top             =   2415
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   1217
         Caption         =   "&Salvar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cFore           =   0
         cFHover         =   0
         cBhover         =   8454143
         LockHover       =   3
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   16777215
      End
      Begin lvButton.lvButtons_H cmdexcluirvis 
         Height          =   690
         Left            =   1440
         TabIndex        =   97
         Top             =   2415
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   1217
         Caption         =   "&Excluir"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cFore           =   0
         cFHover         =   0
         cBhover         =   8454143
         LockHover       =   3
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   16777215
      End
      Begin lvButton.lvButtons_H cmdfecharvis 
         Height          =   690
         Left            =   2715
         TabIndex        =   98
         Top             =   2415
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   1217
         Caption         =   "&Fechar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cFore           =   0
         cFHover         =   0
         cBhover         =   8454143
         LockHover       =   3
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   16777215
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Quiosque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   225
         TabIndex        =   101
         Top             =   300
         Width           =   810
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1200
         TabIndex        =   100
         Top             =   300
         Width           =   420
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Visitante"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   99
         Top             =   1035
         Width           =   750
      End
      Begin VB.Image Imagevis 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1275
         Left            =   4485
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   1170
      End
   End
   Begin VB.Frame Frame1 
      Height          =   975
      Left            =   8175
      TabIndex        =   23
      Top             =   60
      Width           =   1770
      Begin MSMask.MaskEdBox mskdatares 
         Height          =   300
         Left            =   210
         TabIndex        =   24
         Top             =   495
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         ForeColor       =   10509827
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##/##/####"
         PromptChar      =   " "
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   255
         TabIndex        =   25
         Top             =   255
         Width           =   420
      End
   End
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3825
      Left            =   270
      TabIndex        =   9
      Top             =   4440
      Visible         =   0   'False
      Width           =   7875
      _ExtentX        =   13891
      _ExtentY        =   6747
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "TABELA DE SÓCIOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codsoc"
         Caption         =   "Nº SÓCIO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "nome"
         Caption         =   "NOME"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         AllowFocus      =   0   'False
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1409,953
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5279,812
         EndProperty
      EndProperty
   End
   Begin VB.Frame Framequiosques 
      Caption         =   "Cadastro de reserva de quiosque"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3375
      Left            =   1605
      TabIndex        =   1
      Top             =   2775
      Visible         =   0   'False
      Width           =   5910
      Begin VB.TextBox txtsocio 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00A05E03&
         Height          =   300
         Left            =   1275
         MaxLength       =   40
         TabIndex        =   7
         Top             =   1275
         Width           =   4365
      End
      Begin MSMask.MaskEdBox mskcodsocio 
         Height          =   300
         Left            =   210
         TabIndex        =   6
         Top             =   1275
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         ForeColor       =   10509827
         MaxLength       =   6
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "#-####"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox mskdata 
         Height          =   300
         Left            =   1155
         TabIndex        =   4
         Top             =   540
         Width           =   1290
         _ExtentX        =   2275
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         ForeColor       =   10509827
         Enabled         =   0   'False
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##/##/####"
         PromptChar      =   " "
      End
      Begin VB.TextBox txtnumquiosque 
         Appearance      =   0  'Flat
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00A05E03&
         Height          =   300
         Left            =   240
         TabIndex        =   0
         Top             =   540
         Width           =   780
      End
      Begin lvButton.lvButtons_H cmdsalvar 
         Height          =   690
         Left            =   150
         TabIndex        =   72
         Top             =   2415
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   1217
         Caption         =   "&Salvar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cFore           =   0
         cFHover         =   0
         cBhover         =   8454143
         LockHover       =   3
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   16777215
      End
      Begin lvButton.lvButtons_H cmdexcluir 
         Height          =   690
         Left            =   1440
         TabIndex        =   73
         Top             =   2415
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   1217
         Caption         =   "&Excluir"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cFore           =   0
         cFHover         =   0
         cBhover         =   8454143
         LockHover       =   3
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   16777215
      End
      Begin lvButton.lvButtons_H cmdfechar 
         Height          =   690
         Left            =   2715
         TabIndex        =   74
         Top             =   2415
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   1217
         Caption         =   "&Fechar"
         CapAlign        =   2
         BackStyle       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         cFore           =   0
         cFHover         =   0
         cBhover         =   8454143
         LockHover       =   3
         cGradient       =   0
         Mode            =   0
         Value           =   0   'False
         cBack           =   16777215
      End
      Begin VB.Image Image2 
         Appearance      =   0  'Flat
         BorderStyle     =   1  'Fixed Single
         Height          =   1275
         Left            =   4485
         Stretch         =   -1  'True
         Top             =   1800
         Width           =   1170
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sócio"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   1035
         Width           =   480
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   1200
         TabIndex        =   3
         Top             =   300
         Width           =   420
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Quiosque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   225
         TabIndex        =   2
         Top             =   300
         Width           =   810
      End
   End
   Begin VB.Label lblq5 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   13560
      TabIndex        =   14
      Top             =   5790
      Width           =   585
   End
   Begin VB.Shape Shape5 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   13635
      Shape           =   3  'Circle
      Top             =   5790
      Width           =   465
   End
   Begin VB.Label Label15 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "SALÃO SOCIAL"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   6450
      TabIndex        =   87
      Top             =   4695
      Width           =   1140
   End
   Begin VB.Label lblsalsoc 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   6795
      TabIndex        =   86
      Top             =   4965
      Width           =   585
   End
   Begin VB.Shape Shape16 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   6855
      Shape           =   3  'Circle
      Top             =   4965
      Width           =   465
   End
   Begin VB.Shape Shape15 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   15135
      Shape           =   3  'Circle
      Top             =   3450
      Width           =   465
   End
   Begin VB.Label lblchugr 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   15090
      TabIndex        =   82
      Top             =   3465
      Width           =   585
   End
   Begin VB.Label Label13 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "CHUR. GRANDE"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   14745
      TabIndex        =   81
      Top             =   3195
      Width           =   1245
   End
   Begin VB.Label Label12 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "TÊNIS"
      ForeColor       =   &H80000008&
      Height          =   195
      Left            =   4365
      TabIndex        =   80
      Top             =   735
      Width           =   480
   End
   Begin VB.Shape Shape14 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   4365
      Shape           =   3  'Circle
      Top             =   975
      Width           =   465
   End
   Begin VB.Label lbltenis 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   4305
      TabIndex        =   76
      Top             =   975
      Width           =   585
   End
   Begin VB.Label lblq7 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   16440
      TabIndex        =   16
      Top             =   7905
      Width           =   585
   End
   Begin VB.Label lblq6 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   14715
      TabIndex        =   15
      Top             =   5940
      Width           =   585
   End
   Begin VB.Label lblq13 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   17280
      TabIndex        =   22
      Top             =   3270
      Width           =   585
   End
   Begin VB.Label lblq12 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   16560
      TabIndex        =   21
      Top             =   5130
      Width           =   585
   End
   Begin VB.Label lblq11 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   17325
      TabIndex        =   20
      Top             =   4890
      Width           =   585
   End
   Begin VB.Label lblq10 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   17355
      TabIndex        =   19
      Top             =   6780
      Width           =   585
   End
   Begin VB.Label lblq9 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   17190
      TabIndex        =   18
      Top             =   7635
      Width           =   585
   End
   Begin VB.Label lblq8 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   16110
      TabIndex        =   17
      Top             =   6525
      Width           =   585
   End
   Begin VB.Label lblq4 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   14685
      TabIndex        =   13
      Top             =   5175
      Width           =   585
   End
   Begin VB.Label lblq3 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   12645
      TabIndex        =   12
      Top             =   3990
      Width           =   585
   End
   Begin VB.Label lblq2 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   11520
      TabIndex        =   11
      Top             =   3420
      Width           =   585
   End
   Begin VB.Label lblq1 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   9720
      TabIndex        =   10
      Top             =   2760
      Width           =   585
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      Height          =   195
      Left            =   18015
      TabIndex        =   8
      Top             =   3075
      Width           =   90
   End
   Begin VB.Shape Shape13 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   17340
      Shape           =   3  'Circle
      Top             =   3240
      Width           =   465
   End
   Begin VB.Shape Shape12 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   16620
      Shape           =   3  'Circle
      Top             =   5130
      Width           =   465
   End
   Begin VB.Shape Shape11 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   17385
      Shape           =   3  'Circle
      Top             =   4890
      Width           =   465
   End
   Begin VB.Shape Shape10 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   17415
      Shape           =   3  'Circle
      Top             =   6765
      Width           =   465
   End
   Begin VB.Shape Shape9 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   17235
      Shape           =   3  'Circle
      Top             =   7635
      Width           =   465
   End
   Begin VB.Shape Shape8 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   16170
      Shape           =   3  'Circle
      Top             =   6510
      Width           =   465
   End
   Begin VB.Shape Shape7 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   16515
      Shape           =   3  'Circle
      Top             =   7905
      Width           =   465
   End
   Begin VB.Shape Shape6 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   14760
      Shape           =   3  'Circle
      Top             =   5925
      Width           =   465
   End
   Begin VB.Shape Shape4 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   14745
      Shape           =   3  'Circle
      Top             =   5190
      Width           =   465
   End
   Begin VB.Shape Shape3 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   12690
      Shape           =   3  'Circle
      Top             =   3975
      Width           =   465
   End
   Begin VB.Shape Shape2 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   11580
      Shape           =   3  'Circle
      Top             =   3420
      Width           =   465
   End
   Begin VB.Shape Shape1 
      BackColor       =   &H0000C000&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H0000C000&
      Height          =   495
      Left            =   9780
      Shape           =   3  'Circle
      Top             =   2760
      Width           =   465
   End
   Begin VB.Image Image1 
      Height          =   11115
      Left            =   0
      Picture         =   "frmquiosques.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   20475
   End
   Begin VB.Menu mnuvisdadosquiosq 
      Caption         =   "&Visualizar Dados Quiosques"
   End
End
Attribute VB_Name = "Frmquiosques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocio As New ADODB.Recordset
Dim tbreserva As New ADODB.Recordset
Dim tbquiosquevis As New ADODB.Recordset
Dim tbvisitante As New ADODB.Recordset
Dim q1, q2, q3, q4, q5, q6, q7, q8, q9, q10, q11, q12, q13, q14, q15, q16 As Boolean
Dim PosAnterior As Integer

Private Sub cmdexcluir_Click()
   If MsgBox("Exclui sócio do quiosque", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      fechareserva
      If txtnumquiosque = "T" Then
         BancoSQL.Execute "delete from quiosques where quiosque = '14' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
         BancoSQL.Execute "delete from visitaquiosque where quiosque = '14' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
      ElseIf txtnumquiosque = "C" Then
         BancoSQL.Execute "delete from quiosques where quiosque = '15' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
         BancoSQL.Execute "delete from visitaquiosque where quiosque = '15' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
      ElseIf txtnumquiosque = "S" Then
         BancoSQL.Execute "delete from quiosques where quiosque = '16' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
         BancoSQL.Execute "delete from visitaquiosque where quiosque = '16' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
      Else
         BancoSQL.Execute "delete from quiosques where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
         BancoSQL.Execute "delete from visitaquiosque where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
      End If
      Framequiosques.Visible = False
      Framequiosquesvis.Visible = False
      limpacampos
      verificaquiosques
   End If
End Sub

Private Sub cmdexcluirvis_Click()
   If MsgBox("Exclui visitante do quiosque", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      If txtnumquiosque = "T" Then
         BancoSQL.Execute "delete from visitaquiosque where quiosque = '14' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date) and codvisita = '" & msknumvis & "'"
      ElseIf txtnumquiosque = "C" Then
         BancoSQL.Execute "delete from visitaquiosque where quiosque = '15' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date) and codvisita = '" & msknumvis & "'"
      ElseIf txtnumquiosque = "S" Then
         BancoSQL.Execute "delete from visitaquiosque where quiosque = '16' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date) and codvisita = '" & msknumvis & "'"
      Else
         BancoSQL.Execute "delete from visitaquiosque where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date) and codvisita = '" & msknumvis & "'"
      End If
      'Framequiosques.Visible = False
      'Framequiosquesvis.Visible = False
      limpacamposvisita
      verificaquiosques
   End If
End Sub

Private Sub cmdfechaquiosques_Click()
   Picture1.Visible = False
End Sub

Private Sub cmdfechar_Click()
   Framequiosques.Visible = False
   Framequiosquesvis.Visible = False
   limpacampos
End Sub

Private Sub cmdfecharvis_Click()
   Framequiosquesvis.Visible = False
   limpacamposvisita
End Sub

Private Sub cmdsalvar_Click()
   mskcodsocio.PromptInclude = False
   fechareserva
   tbreserva.Open "select * from quiosques where codsoc = '" & mskcodsocio & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
   If Not tbreserva.EOF Then
      If MsgBox("Este sócio já foi cadastrado em outro(s) quiosque(s), confirma mesmo assim", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         fechareserva
         If txtnumquiosque = "T" Then
            tbreserva.Open "select * from quiosques where quiosque = '14' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
         ElseIf txtnumquiosque = "C" Then
            tbreserva.Open "select * from quiosques where quiosque = '15' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
         ElseIf txtnumquiosque = "S" Then
            tbreserva.Open "select * from quiosques where quiosque = '16' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
         Else
            tbreserva.Open "select * from quiosques where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
         End If
         If Not tbreserva.EOF Then
            If txtnumquiosque = "T" Then
               BancoSQL.Execute "update quiosques set codsoc = '" & mskcodsocio & "' where quiosque = '14' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
            ElseIf txtnumquiosque = "C" Then
               BancoSQL.Execute "update quiosques set codsoc = '" & mskcodsocio & "' where quiosque = '15' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
            ElseIf txtnumquiosque = "S" Then
               BancoSQL.Execute "update quiosques set codsoc = '" & mskcodsocio & "' where quiosque = '16' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
            Else
               BancoSQL.Execute "update quiosques set codsoc = '" & mskcodsocio & "' where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)"
            End If
         Else
            If txtnumquiosque = "T" Then
               BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '14', '" & Format(mskdatares, "yyyy/mm/dd") & "')"
            ElseIf txtnumquiosque = "C" Then
               BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '15', '" & Format(mskdatares, "yyyy/mm/dd") & "')"
            ElseIf txtnumquiosque = "S" Then
               BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '16', '" & Format(mskdatares, "yyyy/mm/dd") & "')"
            Else
               BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '" & txtnumquiosque & "', '" & Format(mskdatares, "yyyy/mm/dd") & "')"
            End If
         End If
      End If
   Else
      If txtnumquiosque = "T" Then
        BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '14', '" & Format(mskdatares, "yyyy/mm/dd") & "')"
      ElseIf txtnumquiosque = "C" Then
        BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '15', '" & Format(mskdatares, "yyyy/mm/dd") & "')"
      ElseIf txtnumquiosque = "S" Then
        BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '16', '" & Format(mskdatares, "yyyy/mm/dd") & "')"
      Else
        BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '" & txtnumquiosque & "', '" & Format(mskdatares, "yyyy/mm/dd") & "')"
      End If
   End If
   mskcodsocio.PromptInclude = True
   Framequiosques.Visible = False
   Framequiosquesvis.Visible = False
   limpacampos
   verificaquiosques
End Sub

Private Sub cmdsalvarvis_Click()
   fechaquiosquevis
   tbquiosquevis.Open "select * from visitaquiosque where codvisita = '" & msknumvis & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
   If Not tbquiosquevis.EOF Then
      If MsgBox("Este visitante já foi cadastrado em quiosque(s), confirma mesmo assim", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         fechaquiosquevis
         If txtnumquiosque = "T" Then
            tbquiosquevis.Open "select * from visitaquiosque where quiosque = '14' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
         ElseIf txtnumquiosque = "C" Then
            tbquiosquevis.Open "select * from visitaquiosque where quiosque = '15' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
         ElseIf txtnumquiosque = "S" Then
            tbquiosquevis.Open "select * from visitaquiosque where quiosque = '16' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
         Else
            tbquiosquevis.Open "select * from visitaquiosque where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
         End If
         If tbquiosquevis.EOF Then
            If txtnumquiosque = "T" Then
               BancoSQL.Execute "insert into visitaquiosque(codvisita, quiosque, datares, nomevisita) values('" & msknumvis & "', '14', '" & Format(mskdatares, "yyyy/mm/dd") & "', '" & txtvis & "')"
            ElseIf txtnumquiosque = "C" Then
               BancoSQL.Execute "insert into visitaquiosque(codvisita, quiosque, datares, nomevisita) values('" & msknumvis & "', '15', '" & Format(mskdatares, "yyyy/mm/dd") & "', '" & txtvis & "')"
            ElseIf txtnumquiosque = "S" Then
               BancoSQL.Execute "insert into visitaquiosque(codvisita, quiosque, datares, nomevisita) values('" & msknumvis & "', '16', '" & Format(mskdatares, "yyyy/mm/dd") & "', '" & txtvis & "')"
            Else
               BancoSQL.Execute "insert into visitaquiosque(codvisita, quiosque, datares, nomevisita) values('" & msknumvis & "', '" & txtnumquiosque & "', '" & Format(mskdatares, "yyyy/mm/dd") & "', '" & txtvis & "')"
            End If
         End If
      End If
   Else
      If txtnumquiosque = "T" Then
        BancoSQL.Execute "insert into visitaquiosque(codvisita, quiosque, datares, nomevisita) values('" & msknumvis & "', '14', '" & Format(mskdatares, "yyyy/mm/dd") & "', '" & txtvis & "')"
      ElseIf txtnumquiosque = "C" Then
        BancoSQL.Execute "insert into visitaquiosque(codvisita, quiosque, datares, nomevisita) values('" & msknumvis & "', '15', '" & Format(mskdatares, "yyyy/mm/dd") & "', '" & txtvis & "')"
      ElseIf txtnumquiosque = "S" Then
        BancoSQL.Execute "insert into visitaquiosque(codvisita, quiosque, datares, nomevisita) values('" & msknumvis & "', '16', '" & Format(mskdatares, "yyyy/mm/dd") & "', '" & txtvis & "')"
      Else
        BancoSQL.Execute "insert into visitaquiosque(codvisita, quiosque, datares, nomevisita) values('" & msknumvis & "', '" & txtnumquiosque & "', '" & Format(mskdatares, "yyyy/mm/dd") & "', '" & txtvis & "')"
      End If
   End If
'   Framequiosques.Visible = False
'   Framequiosquesvis.Visible = False
   limpacamposvisita
   verificaquiosques

End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbsocio.EOF Then
         With tbsocio
            mskcodsocio.PromptInclude = False
            If Not IsNull(!codsoc) Then mskcodsocio = Trim(!codsoc)
            If Not IsNull(!nome) Then txtsocio = Trim(!nome)
            On Error GoTo erro1
            Image2.Picture = LoadPicture(mskcodsocio + ".jpg")
            GoTo pula
erro1:
            Image2.Picture = LoadPicture("aguia.jpg")
         End With
      End If
pula:
      mskcodsocio.PromptInclude = True
      dbgridsocio.Visible = False
      mskcodsocio.SetFocus
   ElseIf KeyCode = vbKeyEscape Then
      mskcodsocio.PromptInclude = True
      dbgridsocio.Visible = False
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub dbgridvisitante_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbvisitante.EOF Then
         With tbvisitante
            If Not IsNull(!codvis) Then msknumvis = Trim(!codvis)
            If Not IsNull(!nome) Then txtvis = Trim(!nome)
            On Error GoTo erro1
            mskdatavis.PromptInclude = False
            Imagevis.Picture = LoadPicture("c:\visitantes\" + msknumvis + ".jpg")
            mskdatavis.PromptInclude = True
            GoTo pula
erro1:
            Imagevis.Picture = LoadPicture("aguia.jpg")
         End With
      End If
pula:
      dbgridvisitante.Visible = False
      msknumvis.SetFocus
   ElseIf KeyCode = vbKeyEscape Then
      dbgridvisitante.Visible = False
      msknumvis.SetFocus
   End If
End Sub

Private Sub dbgridvisitaquiosque_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      msknumvis = tbquiosquevis!codvisita
      txtvis = tbquiosquevis!nomevisita
      On Error GoTo erro2
      Imagevis.Picture = LoadPicture("c:\visitantes\" + msknumvis + ".jpg")
      GoTo pula
erro2:
      Imagevis.Picture = LoadPicture("aguia.jpg")
pula:
      
      dbgridvisitaquiosque.Visible = False
   ElseIf KeyCode = vbKeyEscape Then
      dbgridvisitaquiosque.Visible = False
   End If
End Sub

Private Sub Form_Activate()
   Dim i
   mskdatares.PromptInclude = False
   mskdatares = Now
   mskdatares.PromptInclude = True
   verificaquiosques
End Sub

Private Sub lblq1_Click()
   q2 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q1 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 1
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq10_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q10 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 10
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq11_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q12 = q13 = q14 = q15 = q16 = False
   q11 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 11
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq12_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q13 = q14 = q15 = q16 = False
   q12 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 12
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq13_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q14 = q15 = q16 = False
   q13 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 13
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lbltenis_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q15 = q16 = False
   q14 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = "T"
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblchugr_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q16 = False
   q15 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = "C"
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblsalsoc_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = False
   q16 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = "S"
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq2_Click()
   q1 = q3 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q2 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 2
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq3_Click()
   q1 = q2 = q4 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q3 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 3
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq4_Click()
   q1 = q2 = q3 = q5 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q4 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 4
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq5_Click()
   q1 = q2 = q3 = q4 = q6 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q5 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 5
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq6_Click()
   q1 = q2 = q3 = q4 = q5 = q7 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q6 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 6
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq7_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q8 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q7 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 7
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq8_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q9 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q8 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 8
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub lblq9_Click()
   q1 = q2 = q3 = q4 = q5 = q6 = q7 = q8 = q10 = q11 = q12 = q13 = q14 = q15 = q16 = False
   q9 = True
   Framequiosques.Visible = True
   Framequiosquesvis.Visible = True
   txtnumquiosque = 9
   mostrareserva
   mskcodsocio.SetFocus
End Sub

Private Sub mnuvisdadosquiosq_Click()
   Dim i
   i = 0
   While i < 16
      fechareserva
      tbreserva.Open "select * from quiosques where quiosque = '" & i + 1 & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
      If Not tbreserva.EOF Then
         If tbreserva!quiosque = 1 Then
            txtcodsoc1 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome1 = Trim(tbsocio!nome)
               On Error GoTo erro2
               Image3.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro2:
               Image3.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 2 Then
            txtcodsoc2 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome2 = Trim(tbsocio!nome)
               On Error GoTo erro3
               Image4.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro3:
               Image4.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 3 Then
            txtcodsoc3 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome3 = Trim(tbsocio!nome)
               On Error GoTo erro4
               Image5.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro4:
               Image5.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 4 Then
            txtcodsoc4 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome4 = Trim(tbsocio!nome)
               On Error GoTo erro5
               Image6.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro5:
               Image6.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 5 Then
            txtcodsoc5 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome5 = Trim(tbsocio!nome)
               On Error GoTo erro6
               Image7.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro6:
               Image7.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 6 Then
            txtcodsoc6 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome6 = Trim(tbsocio!nome)
               On Error GoTo erro7
               Image8.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro7:
               Image8.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 7 Then
            txtcodsoc7 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome7 = Trim(tbsocio!nome)
               On Error GoTo erro8
               Image14.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro8:
               Image14.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 8 Then
            txtcodsoc8 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome8 = Trim(tbsocio!nome)
               On Error GoTo erro9
               Image13.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro9:
               Image13.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 9 Then
            txtcodsoc9 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome9 = Trim(tbsocio!nome)
               On Error GoTo erro10
               Image12.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro10:
               Image12.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 10 Then
            txtcodsoc10 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome10 = Trim(tbsocio!nome)
               On Error GoTo erro11
               Image11.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro11:
               Image11.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 11 Then
            txtcodsoc11 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome11 = Trim(tbsocio!nome)
               On Error GoTo erro12
               Image10.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro12:
               Image10.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 12 Then
            txtcodsoc12 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome12 = Trim(tbsocio!nome)
               On Error GoTo erro13
               Image9.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro13:
               Image9.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 13 Then
            txtcodsoc13 = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnome13 = Trim(tbsocio!nome)
               On Error GoTo erro14
               Image15.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro14:
               Image15.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 14 Then
            txtcodsoct = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnomet = Trim(tbsocio!nome)
               On Error GoTo erro15
               Image16.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro15:
               Image16.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 15 Then
            txtcodsoccg = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnomecg = Trim(tbsocio!nome)
               On Error GoTo erro16
               Image17.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro16:
               Image17.Picture = LoadPicture("aguia.jpg")
            End If
         ElseIf tbreserva!quiosque = 16 Then
            txtcodsocss = tbreserva!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & tbreserva!codsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               If Not IsNull(tbsocio!nome) Then txtnomess = Trim(tbsocio!nome)
               On Error GoTo erro17
               Image18.Picture = LoadPicture(Format(tbsocio!codsoc, "#####") + ".jpg")
               GoTo pula
erro17:
               Image18.Picture = LoadPicture("aguia.jpg")
            End If
         End If
      End If
pula:
      i = i + 1
   Wend
   Picture1.Visible = True
   
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      If Trim(mskcodsocio) <> "" Then
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocio.EOF Then
            With tbsocio
               If Not IsNull(!nome) Then txtsocio = Trim(!nome)
               On Error GoTo erro2
               Image2.Picture = LoadPicture(mskcodsocio + ".jpg")
               GoTo pula
erro2:
               Image2.Picture = LoadPicture("aguia.jpg")
            End With
pula:
            Framequiosquesvis.Visible = True
            mostrareserva
            txtsocio.SetFocus
         End If
      Else
         fechasocio
         tbsocio.Open "select * from pesqsocnome ('" & txtsocio & "')", BancoSQL
         If Not tbsocio.EOF Then
            Set dbgridsocio.DataSource = tbsocio
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
      mskcodsocio.PromptInclude = True
   End If
End Sub

Private Sub mostrareserva()
   fechareserva
   fechaquiosquevis
   If txtnumquiosque = "T" Then
      tbreserva.Open "select * from quiosques where quiosque = '14' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
      tbquiosquevis.Open "select * from visitaquiosque where quiosque = '14' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
   ElseIf txtnumquiosque = "C" Then
      tbreserva.Open "select * from quiosques where quiosque = '15' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
      tbquiosquevis.Open "select * from visitaquiosque where quiosque = '15' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
   ElseIf txtnumquiosque = "S" Then
      tbreserva.Open "select * from quiosques where quiosque = '16' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
      tbquiosquevis.Open "select * from visitaquiosque where quiosque = '16' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
   Else
      tbreserva.Open "select * from quiosques where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
      tbquiosquevis.Open "select * from visitaquiosque where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
   End If
   mskdata.PromptInclude = False
   mskdata = mskdatares
   mskdata.PromptInclude = True
   mskdatavis.PromptInclude = False
   mskdatavis = mskdatares
   mskdatavis.PromptInclude = True
   txtnquiosquevis = txtnumquiosque
   If Not tbreserva.EOF Then
      If CDate(mskdatares) < CDate(Format(Now, "dd/mm/yyyy")) Then
         cmdsalvar.Enabled = False
      Else
         cmdsalvar.Enabled = True
      End If
      If Not IsNull(tbreserva!codsoc) Then
         mskcodsocio.PromptInclude = False
         mskcodsocio = tbreserva!codsoc
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocio.EOF Then
            If Not IsNull(tbsocio!nome) Then txtsocio = Trim(tbsocio!nome)
            On Error GoTo erro2
            Image2.Picture = LoadPicture(mskcodsocio + ".jpg")
            GoTo pula
erro2:
            Image2.Picture = LoadPicture("aguia.jpg")
         End If
pula:
         mskcodsocio.PromptInclude = True
      End If
      If Not tbquiosquevis.EOF Then
         Set dbgridvisitaquiosque.DataSource = tbquiosquevis
         dbgridvisitaquiosque.Visible = True
      End If
   Else
      cmdsalvar.Enabled = True
   End If
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fechareserva()
   On Error GoTo sai
   tbreserva.Close
sai:
End Sub

Private Sub fechaquiosquevis()
   On Error GoTo sai
   tbquiosquevis.Close
sai:
End Sub

Private Sub fechavisitante()
   On Error GoTo sai
   tbvisitante.Close
sai:
End Sub

Private Sub mskdata_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskcodsocio.SetFocus
End Sub

Private Sub mskdatares_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdatares.PromptInclude = True
      If mskdatares <> "" Then
         verificaquiosques
      End If
   End If
End Sub

Private Sub limpacampos()
   txtnumquiosque = ""
   mskdata.Mask = "  /  /    "
   mskdata.Mask = "##/##/####"
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtsocio = ""
   Image2.Picture = LoadPicture("aguia.jpg")
   txtnquiosquevis = ""
   mskdatavis.Mask = "  /  /    "
   mskdatavis.Mask = "##/##/####"
   msknumvis.Mask = ""
   msknumvis = ""
   txtvis = ""
   Imagevis.Picture = LoadPicture("aguia.jpg")
   txtcodsoc1 = ""
   txtcodsoc2 = ""
   txtcodsoc3 = ""
   txtcodsoc4 = ""
   txtcodsoc5 = ""
   txtcodsoc6 = ""
   txtcodsoc7 = ""
   txtcodsoc8 = ""
   txtcodsoc9 = ""
   txtcodsoc10 = ""
   txtcodsoc11 = ""
   txtcodsoc12 = ""
   txtcodsoc13 = ""
   txtcodsoct = ""
   txtcodsoccg = ""
   txtcodsocss = ""
   txtnome1 = ""
   txtnome2 = ""
   txtnome3 = ""
   txtnome4 = ""
   txtnome5 = ""
   txtnome6 = ""
   txtnome7 = ""
   txtnome8 = ""
   txtnome9 = ""
   txtnome10 = ""
   txtnome11 = ""
   txtnome12 = ""
   txtnome13 = ""
   txtnomet = ""
   txtnomecg = ""
   txtnomess = ""
   Image3.Picture = LoadPicture("")
   Image4.Picture = LoadPicture("")
   Image5.Picture = LoadPicture("")
   Image6.Picture = LoadPicture("")
   Image7.Picture = LoadPicture("")
   Image8.Picture = LoadPicture("")
   Image9.Picture = LoadPicture("")
   Image10.Picture = LoadPicture("")
   Image11.Picture = LoadPicture("")
   Image12.Picture = LoadPicture("")
   Image13.Picture = LoadPicture("")
   Image14.Picture = LoadPicture("")
   Image15.Picture = LoadPicture("")
   Image16.Picture = LoadPicture("")
   Image17.Picture = LoadPicture("")
   Image18.Picture = LoadPicture("")
End Sub

Private Sub limpacamposvisita()
   'txtnquiosquevis = ""
   'mskdatavis.Mask = "  /  /    "
   'mskdatavis.Mask = "##/##/####"
   msknumvis.Mask = ""
   txtvis = ""
   msknumvis = ""
   Imagevis.Picture = LoadPicture("aguia.jpg")
End Sub
Private Sub msknumvis_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Trim(msknumvis) <> "" Then
         fechavisitante
         tbvisitante.Open "select * from visita where codvis = '" & msknumvis & "'", BancoSQL
         If Not tbvisitante.EOF Then
            With tbvisitante
               If Not IsNull(!nome) Then txtvis = Trim(!nome)
               On Error GoTo erro2
               Imagevis.Picture = LoadPicture("c:\visitantes\" + msknumvis + ".jpg")
               GoTo pula
erro2:
               Imagevis.Picture = LoadPicture("aguia.jpg")
            End With
pula:
            txtvis.SetFocus
            
         End If
      Else
         fechavisitante
         tbvisitante.Open "select * from visita where to_ascii(nome) ~* to_ascii('" & txtvis & "')", BancoSQL
         If Not tbvisitante.EOF Then
            Set dbgridvisitante.DataSource = tbvisitante
            dbgridvisitante.Visible = True
            dbgridvisitante.SetFocus
         End If
      End If
   ElseIf KeyCode = vbKeyF1 Then
      fechaquiosquevis
      tbquiosquevis.Open "select * from visitaquiosque where quiosque = '" & txtnumquiosque & "' and cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date)", BancoSQL
      If Not tbquiosquevis.EOF Then
         Set dbgridvisitaquiosque.DataSource = tbquiosquevis
         dbgridvisitaquiosque.Visible = True
         dbgridvisitaquiosque.SetFocus
      End If
   End If
End Sub

Private Sub Picture1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyEscape Then Picture1.Visible = False
End Sub

Private Sub verificaquiosques()
   fechareserva
   tbreserva.Open "select * from quiosques where cast(datares as date) = cast('" & Format(mskdatares, "yyyy/mm/dd") & "' as date) order by quiosque", BancoSQL
   Shape1.BackColor = &HC000&
   Shape2.BackColor = &HC000&
   Shape3.BackColor = &HC000&
   Shape4.BackColor = &HC000&
   Shape5.BackColor = &HC000&
   Shape6.BackColor = &HC000&
   Shape7.BackColor = &HC000&
   Shape8.BackColor = &HC000&
   Shape9.BackColor = &HC000&
   Shape10.BackColor = &HC000&
   Shape11.BackColor = &HC000&
   Shape12.BackColor = &HC000&
   Shape13.BackColor = &HC000&
   Shape14.BackColor = &HC000&
   Shape15.BackColor = &HC000&
   Shape16.BackColor = &HC000&
   While Not tbreserva.EOF
      If tbreserva!quiosque = 1 Then Shape1.BackColor = &HFF&
      If tbreserva!quiosque = 2 Then Shape2.BackColor = &HFF&
      If tbreserva!quiosque = 3 Then Shape3.BackColor = &HFF&
      If tbreserva!quiosque = 4 Then Shape4.BackColor = &HFF&
      If tbreserva!quiosque = 5 Then Shape5.BackColor = &HFF&
      If tbreserva!quiosque = 6 Then Shape6.BackColor = &HFF&
      If tbreserva!quiosque = 7 Then Shape7.BackColor = &HFF&
      If tbreserva!quiosque = 8 Then Shape8.BackColor = &HFF&
      If tbreserva!quiosque = 9 Then Shape9.BackColor = &HFF&
      If tbreserva!quiosque = 10 Then Shape10.BackColor = &HFF&
      If tbreserva!quiosque = 11 Then Shape11.BackColor = &HFF&
      If tbreserva!quiosque = 12 Then Shape12.BackColor = &HFF&
      If tbreserva!quiosque = 13 Then Shape13.BackColor = &HFF&
      If tbreserva!quiosque = 14 Then Shape14.BackColor = &HFF&
      If tbreserva!quiosque = 15 Then Shape15.BackColor = &HFF&
      If tbreserva!quiosque = 16 Then Shape16.BackColor = &HFF&
      tbreserva.MoveNext
   Wend
End Sub
