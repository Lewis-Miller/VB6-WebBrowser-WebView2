VERSION 5.00
Begin VB.Form frmTest 
   Caption         =   "WebBrowser Control Test Harness"
   ClientHeight    =   8400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12600
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   12600
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdBack 
      Caption         =   "<"
      Enabled         =   0   'False
      Height          =   315
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   375
   End
   Begin VB.CommandButton cmdForward 
      Caption         =   ">"
      Enabled         =   0   'False
      Height          =   315
      Left            =   540
      TabIndex        =   1
      Top             =   120
      Width           =   375
   End
   Begin VB.CommandButton cmdRefresh 
      Caption         =   "Reload"
      Height          =   315
      Left            =   960
      TabIndex        =   2
      Top             =   120
      Width           =   735
   End
   Begin VB.CommandButton cmdStop 
      Caption         =   "Stop"
      Height          =   315
      Left            =   1740
      TabIndex        =   3
      Top             =   120
      Width           =   615
   End
   Begin VB.TextBox txtUrl 
      Height          =   315
      Left            =   2400
      TabIndex        =   4
      Text            =   "https://example.com"
      Top             =   120
      Width           =   5895
   End
   Begin VB.CommandButton cmdGo 
      Caption         =   "Go"
      Default         =   -1  'True
      Height          =   315
      Left            =   8340
      TabIndex        =   5
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton cmdHtml 
      Caption         =   "HTML"
      Height          =   315
      Left            =   9060
      TabIndex        =   6
      Top             =   120
      Width           =   735
   End
   Begin VB.CommandButton cmdJs 
      Caption         =   "JS"
      Height          =   315
      Left            =   9840
      TabIndex        =   7
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton cmdDark 
      Caption         =   "Dark"
      Height          =   315
      Left            =   10500
      TabIndex        =   8
      Top             =   120
      Width           =   735
   End
   Begin VB.CommandButton cmdShot 
      Caption         =   "Shot"
      Height          =   315
      Left            =   11280
      TabIndex        =   9
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton cmdPdf 
      Caption         =   "PDF"
      Height          =   315
      Left            =   11940
      TabIndex        =   10
      Top             =   120
      Width           =   555
   End
   Begin TestBrowser.WebBrowser wb 
      Height          =   7215
      Left            =   120
      TabIndex        =   11
      Top             =   540
      Width           =   12375
      _ExtentX        =   21828
      _ExtentY        =   12726
   End
   Begin VB.Label lblStatus 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Ready"
      Height          =   375
      Left            =   120
      TabIndex        =   12
      Top             =   7860
      Width           =   12375
   End
End
Attribute VB_Name = "frmTest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    wb.HomeURL = "https://example.com"
    wb.Navigate txtUrl.Text
End Sub

Private Sub Form_Unload(Cancel As Integer)
    wb.Shutdown
End Sub

Private Sub Form_Resize()
    If ScaleWidth < 2400 Or ScaleHeight < 1800 Then
        Exit Sub
    End If
    wb.Move 120, 540, ScaleWidth - 240, ScaleHeight - 1020
    lblStatus.Move 120, ScaleHeight - 480, ScaleWidth - 240, 375
End Sub

Private Sub cmdBack_Click()
    wb.GoBack
End Sub

Private Sub cmdForward_Click()
    wb.GoForward
End Sub

Private Sub cmdRefresh_Click()
    wb.Refresh2 REFRESH_COMPLETELY
End Sub

Private Sub cmdStop_Click()
    wb.Stop_
End Sub

Private Sub cmdGo_Click()
    wb.Navigate2 txtUrl.Text
End Sub

Private Sub cmdHtml_Click()
    wb.NavigateToString "<html><body style='font-family:sans-serif;padding:24px'><h1>Hello WebBrowser!</h1><p id='msg'>Loaded via NavigateToString.</p></body></html>"
End Sub

Private Sub cmdJs_Click()
    Dim vRes As Variant
    Dim sRes As String

    vRes = wb.jsRun("eval", "6 * 7")
    If IsObject(vRes) Then
        sRes = "[Object]"
    ElseIf IsNull(vRes) Then
        sRes = "Null"
    Else
        sRes = CStr(vRes)
    End If
    wb.InjectCSS "body { border-top: 4px solid #0078d4; }"
    lblStatus.Caption = "jsRun(6*7)=" & sRes & " | len(HTML)=" & Len(wb.DocumentHTML)
End Sub

Private Sub cmdDark_Click()
    If wb.PreferredColorScheme = wbColorSchemeDark Then
        wb.PreferredColorScheme = wbColorSchemeLight
    Else
        wb.PreferredColorScheme = wbColorSchemeDark
    End If
    lblStatus.Caption = "ColorScheme=" & wb.PreferredColorScheme
End Sub

Private Sub cmdShot_Click()
    If wb.SaveScreenshot(App.Path & "\screenshot.png", wbImagePNG) Then
        lblStatus.Caption = "Saved screenshot.png"
    Else
        lblStatus.Caption = "SaveScreenshot failed"
    End If
End Sub

Private Sub cmdPdf_Click()
    If wb.PrintToPdf(App.Path & "\page.pdf") Then
        lblStatus.Caption = "Saved page.pdf"
    Else
        lblStatus.Caption = "PrintToPdf failed"
    End If
End Sub

Private Sub wb_InitComplete()
    lblStatus.Caption = "Initialized: WebView2 " & wb.BrowserVersion
End Sub

Private Sub wb_BeforeNavigate2(ByVal pDisp As Object, URL As Variant, Flags As Variant, TargetFrameName As Variant, PostData As Variant, Headers As Variant, Cancel As Boolean)
    lblStatus.Caption = "Navigating: " & CStr(URL)
End Sub

Private Sub wb_NavigateComplete2(ByVal pDisp As Object, URL As Variant)
    txtUrl.Text = CStr(URL)
End Sub

Private Sub wb_DocumentComplete(ByVal pDisp As Object, URL As Variant)
    txtUrl.Text = CStr(URL)
    lblStatus.Caption = "Complete (" & wb.LocationName & ") ReadyState=" & wb.ReadyState
End Sub

Private Sub wb_NavigateError(ByVal pDisp As Object, URL As Variant, Frame As Variant, StatusCode As Variant, Cancel As Boolean)
    lblStatus.Caption = "Navigation error " & CStr(StatusCode) & " on " & CStr(URL)
End Sub

Private Sub wb_TitleChange(ByVal Text As String)
    Caption = "WebBrowser Test - " & Text
End Sub

Private Sub wb_StatusTextChange(ByVal Text As String)
    If LenB(Text) <> 0 Then
        lblStatus.Caption = Text
    End If
End Sub

Private Sub wb_CommandStateChange(ByVal Command As Long, ByVal Enable As Boolean)
    If Command = CSC_NAVIGATEBACK Then
        cmdBack.Enabled = Enable
    ElseIf Command = CSC_NAVIGATEFORWARD Then
        cmdForward.Enabled = Enable
    End If
End Sub
