VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form FrmMain 
   Caption         =   "Form Main"
   ClientHeight    =   8865
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   14325
   LinkTopic       =   "Form1"
   ScaleHeight     =   8865
   ScaleWidth      =   14325
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdUnderline 
      Caption         =   "U"
      Height          =   375
      Left            =   2160
      TabIndex        =   3
      Top             =   120
      Width           =   735
   End
   Begin VB.CommandButton CmdItalic 
      Caption         =   "I"
      Height          =   375
      Left            =   1200
      TabIndex        =   2
      Top             =   120
      Width           =   735
   End
   Begin VB.CommandButton CmdBold 
      Caption         =   "B"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   735
   End
   Begin RichTextLib.RichTextBox RTBEditor 
      Height          =   7935
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   14055
      _ExtentX        =   24791
      _ExtentY        =   13996
      _Version        =   393217
      ScrollBars      =   3
      TextRTF         =   $"FrmMain.frx":0000
   End
End
Attribute VB_Name = "FrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CmdBold_Click()
    RTBEditor.SelBold = True
End Sub

Private Sub CmdItalic_Click()
    RTBEditor.SelItalic = True
End Sub

Private Sub CmdUnderline_Click()
    RTBEditor.SelUnderline = True
End Sub
