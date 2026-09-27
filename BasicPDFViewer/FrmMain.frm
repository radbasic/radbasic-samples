VERSION 5.00
Object = "{05BFD3F1-6319-4F30-B752-C7A22889BCC4}#1.0#0"; "AcroPDF.dll"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmMain 
   Caption         =   "Form Main"
   ClientHeight    =   12480
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   11580
   LinkTopic       =   "Form1"
   ScaleHeight     =   12480
   ScaleWidth      =   11580
   StartUpPosition =   3  'Windows Default
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   9840
      Top             =   11640
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin AcroPDFLibCtl.AcroPDF AcroPDF1 
      Height          =   11055
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11535
      _cx             =   5080
      _cy             =   5080
   End
   Begin VB.Menu MnuFile 
      Caption         =   "&File"
      Begin VB.Menu MnuOpen 
         Caption         =   "&Open"
      End
      Begin VB.Menu MnuFileSepa1 
         Caption         =   "-"
      End
      Begin VB.Menu MnuFileExit 
         Caption         =   "&Exit"
      End
   End
   Begin VB.Menu MnuHelp 
      Caption         =   "Help"
      Begin VB.Menu MnuHelpAbout 
         Caption         =   "&About"
      End
   End
End
Attribute VB_Name = "FrmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit


Private Sub Form_Resize()
    ' To avoid error when window  is minimized and ScaleHeight value is 0
    If Me.WindowState = vbMinimized Then Exit Sub
    
    ' Adjust the main control
    AcroPDF1.Top = 0
    AcroPDF1.Left = 0
    AcroPDF1.Width = Me.ScaleWidth
    AcroPDF1.Height = Me.ScaleHeight
End Sub

Private Sub MnuFileExit_Click()
    End
End Sub

Private Sub MnuHelpAbout_Click()
    MsgBox "Basic PDF Viewer for RAD Basic using Adobe PDF ActiveX Control"
End Sub

Private Sub MnuOpen_Click()
    Dim pdfPath As String
    
    CommonDialog1.Filter = "PDF Files (*.pdf)|*.pdf|All Files (*.*)|*.*"
    CommonDialog1.FilterIndex = 1
    
    CommonDialog1.DialogTitle = "Open PDF file"
    CommonDialog1.InitDir = App.Path
    
    
    CommonDialog1.ShowOpen
    
    pdfPath = CommonDialog1.FileName
    
    If (pdfPath <> "") Then
        LoadPDF pdfPath
    End If
End Sub

Private Sub LoadPDF(pdfPath As String)
    Dim LoadedOk As Boolean
    
    LoadedOk = AcroPDF1.LoadFile(pdfPath)
    
    If Not LoadedOk Then
        ' MsgBox "Error loading PDF file!", vbOKOnly & vbCritical, "Error"
        MsgBox "Error loading PDF file!", vbCritical, "Error"
    End If
    
End Sub
