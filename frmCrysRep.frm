VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Begin VB.Form frmCrysRep 
   ClientHeight    =   9465
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   18030
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   9465
   ScaleWidth      =   18030
   WindowState     =   2  'Maximized
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   12575
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   17535
      DisplayGroupTree=   -1  'True
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   0   'False
      DisplayBorder   =   -1  'True
      DisplayTabs     =   -1  'True
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   0   'False
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
   End
End
Attribute VB_Name = "frmCrysRep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private CRApp As New CRAXDDRT.Application
Private CRRep As New CRAXDDRT.Report
Private Conn As New ADODB.Connection


Private Sub Form_Load()
Set CRRep = CRApp.OpenReport(App.Path & "\Reports\OrderReceipt.rpt")
Set Conn = New ADODB.Connection


'Conn.ConnectionString = "Driver={Microsoft Access Driver (*.mdb, *.accdb)};Dbq=E:\MMS\MMS2003.mdb;Uid=;Pwd=;"
'Conn.ConnectionString = "ODBC(DSN=MyMMSNew);DBQ=E:\MMS\MMS2003.mdb;Uid=;Pwd=;"
'Conn.ConnectionString = "Driver;={Microsoft Access Driver (*.mdb *.accdb)};DBQ=E:\MMS\MMS2003.mdb;Uid=;Pwd=;"
'provider=Microsoft.ACE.OLEDB.12.0;data source=E:\MMS\MMS2003.mdb

'Working fine for MDB
Conn.ConnectionString = "provider=Microsoft.Jet.OLEDB.4.0;data source=" & App.Path & "\MMF-S.mdb"
Conn.Open

CRViewer1.ReportSource = CRRep
CRViewer1.ViewReport


End Sub
