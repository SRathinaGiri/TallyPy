#include "hmg.ch"

#define APP_TITLE "Tally HMG Exporter"
#define APP_VERSION "1.3.1"
#define PROJECT_URL "https://github.com/SRathinaGiri/TallyPy/tree/main/HMG"
STATIC s_hBundle := {=>}
STATIC s_lBusy := .F.
STATIC s_lCancel := .F.
STATIC s_lConnected := .F.
MEMVAR aVoucherRows, aAllVoucherRows, aLedgerRows, aStockItemRows, aStockVoucherRows

FUNCTION Main()
   PUBLIC aVoucherRows := {}
   PUBLIC aAllVoucherRows := {}
   PUBLIC aLedgerRows := {}
   PUBLIC aStockItemRows := {}
   PUBLIC aStockVoucherRows := {}

   SET MULTIPLE OFF
   SET DATE BRITISH
   SET CENTURY ON
   SET TOOLTIPSTYLE BALLOON

   SET WINDOW MAIN OFF
   ShowStartupSplash()
   SET WINDOW MAIN ON

   DEFINE WINDOW MainForm ;
      AT 20, 20 ;
      WIDTH 1260 ;
      HEIGHT 820 ;
      TITLE APP_TITLE ;
      ICON "MAINICON" ;
      MAIN ;
      ON INIT AppInit()

      DEFINE TOOLBAR MainToolbar BUTTONSIZE 125, 46 IMAGESIZE 30, 30 FONT "Segoe UI" SIZE 9 FLAT RIGHTTEXT BORDER
         BUTTON BtnConnect CAPTION "Connect" PICTURE "BTN_CONNECT" ;
            TOOLTIP "Test the Tally connection and detect the active company and period." ACTION ConnectTally()
         BUTTON BtnConnectLoad CAPTION "Connect + Load" PICTURE "BTN_CONNECT_LOAD" ;
            TOOLTIP "Connect to Tally and immediately load all tables when the connection succeeds." ACTION ConnectAndLoad()
         BUTTON BtnLoad CAPTION "Load" PICTURE "BTN_LOAD" ;
            TOOLTIP "Load all tables. This is enabled after a successful connection." ACTION LoadTables() SEPARATOR
         BUTTON BtnCancel CAPTION "Cancel" PICTURE "BTN_CANCEL" ;
            TOOLTIP "Stop the load now, including a request Tally is still working on." ACTION RequestCancel() SEPARATOR
         BUTTON BtnBrowse CAPTION "Browse" PICTURE "BTN_BROWSE" ;
            TOOLTIP "Choose the folder where CSV files will be written." ACTION ChooseFolder()
         BUTTON BtnExport CAPTION "Export" PICTURE "BTN_EXPORT" ;
            TOOLTIP "Export every loaded table as a UTF-8 CSV file." ACTION ExportAll()
         BUTTON BtnClear CAPTION "Clear" PICTURE "BTN_CLEAR" ;
            TOOLTIP "Clear all loaded rows, counts, and totals from the application." ACTION ClearResults() SEPARATOR
         BUTTON BtnAbout CAPTION "About" PICTURE "BTN_ABOUT" ;
            TOOLTIP "Show application details and the source-code link." ACTION ShowAbout()
         BUTTON BtnExit CAPTION "Exit" PICTURE "BTN_EXIT" ;
            TOOLTIP "Close Tally Exporter." ACTION RequestExit()
      END TOOLBAR

      @ 60, 12 FRAME FrameConnection CAPTION "Tally connection and period" WIDTH 612 HEIGHT 128
      @ 88, 25 LABEL LblHost VALUE "Host" WIDTH 80 HEIGHT 24
      @ 86, 105 TEXTBOX TxtHost VALUE "localhost" WIDTH 180 HEIGHT 24 ON CHANGE InvalidateConnection()
      @ 88, 310 LABEL LblPort VALUE "Port" WIDTH 55 HEIGHT 24
      @ 86, 365 TEXTBOX TxtPort VALUE "9000" WIDTH 90 HEIGHT 24 NUMERIC MAXLENGTH 5 ON CHANGE InvalidateConnection()
      @ 122, 25 LABEL LblCompany VALUE "Company" WIDTH 80 HEIGHT 24
      @ 120, 105 TEXTBOX TxtCompany VALUE "" WIDTH 350 HEIGHT 24
      @ 156, 25 LABEL LblFrom VALUE "From date" WIDTH 80 HEIGHT 24
      @ 154, 105 TEXTBOX TxtFrom VALUE "" WIDTH 140 HEIGHT 24 TOOLTIP "YYYYMMDD, YYYY-MM-DD or DD-MM-YYYY"
      @ 156, 270 LABEL LblTo VALUE "To date" WIDTH 70 HEIGHT 24
      @ 154, 335 TEXTBOX TxtTo VALUE "" WIDTH 120 HEIGHT 24 TOOLTIP "YYYYMMDD, YYYY-MM-DD or DD-MM-YYYY"

      @ 60, 640 FRAME FrameDetected CAPTION "Detected / export" WIDTH 592 HEIGHT 128
      @ 88, 653 LABEL LblDetected VALUE "Detected" WIDTH 75 HEIGHT 24
      @ 86, 730 TEXTBOX TxtDetected VALUE "" WIDTH 480 HEIGHT 24 READONLY
      @ 122, 653 LABEL LblFolder VALUE "Folder" WIDTH 75 HEIGHT 24
      @ 120, 730 TEXTBOX TxtFolder VALUE "" WIDTH 480 HEIGHT 24
      @ 154, 653 CHECKBOX ChkOverwrite CAPTION "Overwrite existing CSV files" VALUE .F. WIDTH 240 HEIGHT 24 TOOLTIP "Allow export to replace CSV files that already exist."
      @ 156, 905 LABEL LblChunk VALUE "Chunks" WIDTH 55 HEIGHT 24
      @ 153, 960 COMBOBOX CmbChunk ITEMS { "Vouchers", "Month", "Week", "Day" } VALUE 1 WIDTH 100 HEIGHT 120 ;
         TOOLTIP "How much data each request to Tally asks for. Vouchers: up to the number on the right per request. Smaller chunks keep each request short; the total time stays about the same." ;
         ON CHANGE ChunkModeChanged()
      @ 154, 1068 TEXTBOX TxtChunkSize VALUE 5000 WIDTH 70 HEIGHT 24 NUMERIC MAXLENGTH 7 RIGHTALIGN ;
         TOOLTIP "Vouchers per request (minimum 100)."
      @ 156, 1144 LABEL LblChunkUnit VALUE "vouchers" WIDTH 66 HEIGHT 24

      DEFINE TAB TabData ;
         AT 200, 12 ;
         WIDTH 1220 ;
         HEIGHT 430

         PAGE "Summary"
            @ 35, 10 FRAME FrameCounts CAPTION "Counts" WIDTH 250 HEIGHT 330
            @ 72, 30 LABEL LblCountVouchers VALUE "Vouchers" WIDTH 120 HEIGHT 24 FONT "Segoe UI" SIZE 11
            @ 68, 155 LABEL ValCountVouchers VALUE "0" WIDTH 80 HEIGHT 30 FONT "Segoe UI" SIZE 18 BOLD RIGHTALIGN
            @ 122, 30 LABEL LblCountAllVouchers VALUE "All Vouchers" WIDTH 120 HEIGHT 24 FONT "Segoe UI" SIZE 11
            @ 118, 155 LABEL ValCountAllVouchers VALUE "0" WIDTH 80 HEIGHT 30 FONT "Segoe UI" SIZE 18 BOLD RIGHTALIGN
            @ 172, 30 LABEL LblCountLedgers VALUE "Ledgers" WIDTH 120 HEIGHT 24 FONT "Segoe UI" SIZE 11
            @ 168, 155 LABEL ValCountLedgers VALUE "0" WIDTH 80 HEIGHT 30 FONT "Segoe UI" SIZE 18 BOLD RIGHTALIGN
            @ 222, 30 LABEL LblCountStock VALUE "Stock Items" WIDTH 120 HEIGHT 24 FONT "Segoe UI" SIZE 11
            @ 218, 155 LABEL ValCountStock VALUE "0" WIDTH 80 HEIGHT 30 FONT "Segoe UI" SIZE 18 BOLD RIGHTALIGN
            @ 272, 30 LABEL LblCountInventory VALUE "Stock Vouchers" WIDTH 120 HEIGHT 24 FONT "Segoe UI" SIZE 11
            @ 268, 155 LABEL ValCountInventory VALUE "0" WIDTH 80 HEIGHT 30 FONT "Segoe UI" SIZE 18 BOLD RIGHTALIGN

            @ 35, 275 FRAME FrameAccounting CAPTION "Accounting Totals" WIDTH 915 HEIGHT 330
            @ 72, 300 LABEL LblTotalTable VALUE "Table" WIDTH 130 HEIGHT 24 FONT "Segoe UI" SIZE 11 BOLD
            @ 72, 430 LABEL LblTotalAmount VALUE "Amount" WIDTH 165 HEIGHT 24 FONT "Segoe UI" SIZE 11 BOLD RIGHTALIGN
            @ 72, 605 LABEL LblTotalDebit VALUE "Debit Amount" WIDTH 165 HEIGHT 24 FONT "Segoe UI" SIZE 11 BOLD RIGHTALIGN
            @ 72, 780 LABEL LblTotalCredit VALUE "Credit Amount" WIDTH 165 HEIGHT 24 FONT "Segoe UI" SIZE 11 BOLD RIGHTALIGN
            @ 72, 955 LABEL LblTotalBalance VALUE "Debit - Credit" WIDTH 165 HEIGHT 24 FONT "Segoe UI" SIZE 11 BOLD RIGHTALIGN

            @ 130, 300 LABEL LblVoucherTotals VALUE "Vouchers" WIDTH 130 HEIGHT 30 FONT "Segoe UI" SIZE 12
            @ 124, 430 LABEL ValVoucherAmount VALUE "0.00" WIDTH 165 HEIGHT 36 FONT "Segoe UI" SIZE 16 BOLD RIGHTALIGN
            @ 124, 605 LABEL ValVoucherDebit VALUE "0.00" WIDTH 165 HEIGHT 36 FONT "Segoe UI" SIZE 16 BOLD RIGHTALIGN
            @ 124, 780 LABEL ValVoucherCredit VALUE "0.00" WIDTH 165 HEIGHT 36 FONT "Segoe UI" SIZE 16 BOLD RIGHTALIGN
            @ 124, 955 LABEL ValVoucherBalance VALUE "0.00" WIDTH 165 HEIGHT 36 FONT "Segoe UI" SIZE 16 BOLD RIGHTALIGN

            @ 205, 300 LABEL LblAllVoucherTotals VALUE "All Vouchers" WIDTH 130 HEIGHT 30 FONT "Segoe UI" SIZE 12
            @ 199, 430 LABEL ValAllVoucherAmount VALUE "0.00" WIDTH 165 HEIGHT 36 FONT "Segoe UI" SIZE 16 BOLD RIGHTALIGN
            @ 199, 605 LABEL ValAllVoucherDebit VALUE "0.00" WIDTH 165 HEIGHT 36 FONT "Segoe UI" SIZE 16 BOLD RIGHTALIGN
            @ 199, 780 LABEL ValAllVoucherCredit VALUE "0.00" WIDTH 165 HEIGHT 36 FONT "Segoe UI" SIZE 16 BOLD RIGHTALIGN
            @ 199, 955 LABEL ValAllVoucherBalance VALUE "0.00" WIDTH 165 HEIGHT 36 FONT "Segoe UI" SIZE 16 BOLD RIGHTALIGN
         END PAGE

         PAGE "Vouchers"
            @ 35, 10 GRID GridVouchers WIDTH 1190 HEIGHT 340 ;
               HEADERS { "Date", "Type", "Base type", "Number", "Ledger", "MasterID", "Amount", "Dr/Cr", "Debit", "Credit", "Parent", "Primary group", "Nature", "Group nature", "PAN", "Party", "Party GSTIN", "Ledger GSTIN", "Narration", "Optional", "Company", "From", "To", "Contra", "Voucher ID" } ;
               WIDTHS { 85, 110, 110, 90, 170, 75, 95, 55, 95, 95, 130, 130, 80, 95, 90, 150, 110, 110, 220, 65, 180, 85, 85, 260, 80 } ;
               JUSTIFY { GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_RIGHT, GRID_JTFY_LEFT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT } ;
               VIRTUAL ITEMCOUNT 0 ON QUERYDATA QueryVouchers()
         END PAGE

         PAGE "All vouchers"
            @ 35, 10 GRID GridAllVouchers WIDTH 1190 HEIGHT 340 ;
               HEADERS { "Date", "Type", "Base type", "Number", "Ledger", "MasterID", "Amount", "Dr/Cr", "Debit", "Credit", "Parent", "Primary group", "Nature", "Group nature", "PAN", "Party", "Party GSTIN", "Ledger GSTIN", "Narration", "Optional", "Company", "From", "To", "Category", "Contra", "Voucher ID" } ;
               WIDTHS { 85, 110, 110, 90, 170, 75, 95, 55, 95, 95, 130, 130, 80, 95, 90, 150, 110, 110, 220, 65, 180, 85, 85, 90, 260, 80 } ;
               JUSTIFY { GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_RIGHT, GRID_JTFY_LEFT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT } ;
               VIRTUAL ITEMCOUNT 0 ON QUERYDATA QueryAllVouchers()
         END PAGE

         PAGE "Ledgers"
            @ 35, 10 GRID GridLedgers WIDTH 1190 HEIGHT 340 ;
               HEADERS { "MasterID", "Name", "Primary group", "Nature", "Group nature", "PAN", "Starting", "Currency", "State", "Parent", "GSTIN", "Opening", "Closing", "Company", "From", "To" } ;
               WIDTHS { 75, 190, 140, 85, 100, 90, 85, 90, 100, 150, 120, 100, 100, 180, 85, 85 } ;
               JUSTIFY { GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT } ;
               VIRTUAL ITEMCOUNT 0 ON QUERYDATA QueryLedgers()
         END PAGE

         PAGE "Stock items"
            @ 35, 10 GRID GridStockItems WIDTH 1190 HEIGHT 340 ;
               HEADERS { "Name", "Parent", "Category", "Ledger", "Opening qty", "Opening value", "Basic value", "Basic qty", "Opening rate", "Closing qty", "Closing value", "Closing rate", "Company", "From", "To" } ;
               WIDTHS { 190, 140, 120, 160, 100, 100, 100, 100, 100, 100, 100, 100, 180, 85, 85 } ;
               JUSTIFY { GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT } ;
               VIRTUAL ITEMCOUNT 0 ON QUERYDATA QueryStockItems()
         END PAGE

         PAGE "Stock vouchers"
            @ 35, 10 GRID GridStockVouchers WIDTH 1190 HEIGHT 340 ;
               HEADERS { "Date", "Type", "Number", "Stock item", "Quantity", "Rate", "Amount", "Godown", "Batch", "Narration", "Company", "From", "To" } ;
               WIDTHS { 85, 120, 90, 190, 100, 95, 100, 130, 110, 220, 180, 85, 85 } ;
               JUSTIFY { GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_LEFT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT, GRID_JTFY_RIGHT } ;
               VIRTUAL ITEMCOUNT 0 ON QUERYDATA QueryStockVouchers()
         END PAGE
      END TAB

      @ 642, 12 LABEL LblSummary VALUE "No data loaded" WIDTH 1220 HEIGHT 24 BOLD
      @ 670, 12 EDITBOX EdtLog VALUE "" WIDTH 1220 HEIGHT 94 READONLY NOHSCROLL

      DEFINE STATUSBAR
         STATUSITEM "Ready" WIDTH 1040
         STATUSITEM "HMG 64-bit native build" WIDTH 190
      END STATUSBAR
   END WINDOW

   MainForm.BtnCancel.Enabled := .F.
   MainForm.BtnLoad.Enabled := .F.
   ResetSummary()
   CENTER WINDOW MainForm
   ACTIVATE WINDOW MainForm
RETURN NIL

/*
 * Startup artwork is compiled into TallyExporter.exe as the SPLASH PNG
 * resource. Clicking the banner, pressing Escape, or waiting three seconds
 * continues to MainForm.
 */
STATIC PROCEDURE ShowStartupSplash()
   DEFINE WINDOW SplashForm ;
      AT 0, 0 ;
      WIDTH 900 ;
      HEIGHT 300 ;
      NOCAPTION ;
      NOSYSMENU ;
      NOSIZE ;
      NOMINIMIZE ;
      NOMAXIMIZE ;
      TOPMOST ;
      CHILD

      @ 0, 0 IMAGE ImgSplash PICTURE "SPLASH" WIDTH 900 HEIGHT 300 STRETCH ;
         ACTION SplashForm.Release

      DEFINE TIMER SplashTimer INTERVAL 3000 ACTION {|| SplashForm.SplashTimer.Release, SplashForm.Release }
      ON KEY ESCAPE ACTION SplashForm.Release
   END WINDOW

   CENTER WINDOW SplashForm
   ACTIVATE WINDOW SplashForm
RETURN

STATIC PROCEDURE AppInit()
   LOCAL cDocs := GetEnv( "USERPROFILE" ) + "\Documents\Tally Exports"
   IF Empty( GetEnv( "USERPROFILE" ) )
      cDocs := GetCurrentFolder()
   ENDIF
   MainForm.TxtFolder.Value := cDocs
   LogMessage( "Ready." )
RETURN

STATIC PROCEDURE SetBusy( lBusy, cStatus )
   s_lBusy := lBusy
   MainForm.TxtHost.Enabled := ! lBusy
   MainForm.TxtPort.Enabled := ! lBusy
   MainForm.TxtCompany.Enabled := ! lBusy
   MainForm.TxtFrom.Enabled := ! lBusy
   MainForm.TxtTo.Enabled := ! lBusy
   MainForm.BtnConnect.Enabled := ! lBusy
   MainForm.BtnConnectLoad.Enabled := ! lBusy
   MainForm.BtnLoad.Enabled := ! lBusy .AND. s_lConnected
   MainForm.BtnBrowse.Enabled := ! lBusy
   MainForm.BtnExport.Enabled := ! lBusy
   MainForm.BtnClear.Enabled := ! lBusy
   MainForm.BtnAbout.Enabled := ! lBusy
   MainForm.BtnExit.Enabled := ! lBusy
   MainForm.BtnCancel.Enabled := lBusy
   MainForm.TabData.Enabled := ! lBusy
   MainForm.CmbChunk.Enabled := ! lBusy
   MainForm.TxtChunkSize.Enabled := ! lBusy .AND. MainForm.CmbChunk.Value == 1
   MainForm.StatusBar.Item( 1 ) := cStatus
   DO EVENTS
RETURN

STATIC FUNCTION ConnectTally()
   LOCAL hResult, lOk := .F.
   IF s_lBusy
      RETURN .F.
   ENDIF
   s_lCancel := .F.
   s_lConnected := .F.
   SetBusy( .T., "Connecting to Tally..." )
   LogMessage( "Connecting to " + AllTrim( MainForm.TxtHost.Value ) + ":" + LTrim( Str( MainForm.TxtPort.Value ) ) )
   hResult := TallyCompanyInfo( AllTrim( MainForm.TxtHost.Value ), LTrim( Str( MainForm.TxtPort.Value ) ) )
   IF hResult[ "ok" ]
      MainForm.TxtDetected.Value := hResult[ "name" ] + "  (" + FormatTallyDate( hResult[ "from" ] ) + " to " + FormatTallyDate( hResult[ "to" ] ) + ")"
      IF Empty( AllTrim( MainForm.TxtCompany.Value ) )
         MainForm.TxtCompany.Value := hResult[ "name" ]
      ENDIF
      IF Empty( AllTrim( MainForm.TxtFrom.Value ) )
         MainForm.TxtFrom.Value := hResult[ "from" ]
      ENDIF
      IF Empty( AllTrim( MainForm.TxtTo.Value ) )
         MainForm.TxtTo.Value := hResult[ "to" ]
      ENDIF
      s_lConnected := .T.
      lOk := .T.
      LogMessage( "Connected. Active company: " + hResult[ "name" ] )
      SetBusy( .F., "Connected to " + hResult[ "name" ] )
   ELSE
      LogMessage( "Connection failed: " + hResult[ "error" ] )
      SetBusy( .F., "Connection failed" )
      MsgStop( hResult[ "error" ], APP_TITLE )
   ENDIF
RETURN lOk

STATIC PROCEDURE ConnectAndLoad()
   IF ConnectTally()
      DO EVENTS
      LoadTables()
   ENDIF
RETURN

STATIC PROCEDURE InvalidateConnection()
   IF ! s_lBusy
      s_lConnected := .F.
      IF IsWindowDefined( MainForm )
         IF IsControlDefined( BtnLoad, MainForm )
            MainForm.BtnLoad.Enabled := .F.
         ENDIF
      ENDIF
   ENDIF
RETURN

STATIC PROCEDURE LoadTables()
   LOCAL hResult, cPort
   IF s_lBusy
      RETURN
   ENDIF
   IF ! s_lConnected
      MsgExclamation( "Connect to Tally successfully before loading tables.", APP_TITLE )
      RETURN
   ENDIF
   s_lCancel := .F.
   cPort := LTrim( Str( MainForm.TxtPort.Value ) )
   SetBusy( .T., "Loading Tally tables..." )
   LogMessage( "Load started. TDL collections will be injected into Tally." )
   WAIT WINDOW "Loading tables from Tally... You can continue to use Cancel." NOWAIT
   DO EVENTS
   hResult := TallyLoadAll( AllTrim( MainForm.TxtHost.Value ), cPort, ;
      AllTrim( MainForm.TxtCompany.Value ), AllTrim( MainForm.TxtFrom.Value ), ;
      AllTrim( MainForm.TxtTo.Value ), { |c| LogMessage( c ) }, { || s_lCancel }, ;
      { "Vouchers", "Month", "Week", "Day" }[ Max( 1, MainForm.CmbChunk.Value ) ], ;
      Max( 100, MainForm.TxtChunkSize.Value ), ;
      { |cStage, nSec| MainForm.StatusBar.Item( 1 ) := iif( Empty( cStage ), "Loading", cStage ) + ;
         ": waiting for Tally, " + LTrim( Str( nSec ) ) + " s" } )
   WAIT CLEAR
   DO EVENTS
   IF hResult[ "ok" ]
      s_hBundle := hResult
      BindVirtualGridRows( hResult )
      MainForm.TxtDetected.Value := hResult[ "company" ] + "  (" + FormatTallyDate( hResult[ "from" ] ) + " to " + FormatTallyDate( hResult[ "to" ] ) + ")"
      UpdateSummary( hResult )
      MainForm.LblSummary.Value := "Rows: vouchers " + NToC( Len( hResult[ "vouchers" ] ) ) + ;
         " | all vouchers " + NToC( Len( hResult[ "allvouchers" ] ) ) + ;
         " | ledgers " + NToC( Len( hResult[ "ledgers" ] ) ) + ;
         " | stock items " + NToC( Len( hResult[ "stock" ] ) ) + ;
         " | stock vouchers " + NToC( Len( hResult[ "inventory" ] ) )
      SetBusy( .F., "Loaded data for " + hResult[ "company" ] )
      LogMessage( "Load completed successfully." )
   ELSE
      SetBusy( .F., iif( s_lCancel, "Cancelled", "Load failed" ) )
      LogMessage( hResult[ "error" ] )
      IF ! s_lCancel
         MsgStop( hResult[ "error" ], APP_TITLE )
      ENDIF
   ENDIF
RETURN

STATIC PROCEDURE DisableVirtualGridUpdates()
   MainForm.GridVouchers.DisableUpdate()
   MainForm.GridAllVouchers.DisableUpdate()
   MainForm.GridLedgers.DisableUpdate()
   MainForm.GridStockItems.DisableUpdate()
   MainForm.GridStockVouchers.DisableUpdate()
RETURN

STATIC PROCEDURE EnableVirtualGridUpdates()
   MainForm.GridVouchers.EnableUpdate()
   MainForm.GridAllVouchers.EnableUpdate()
   MainForm.GridLedgers.EnableUpdate()
   MainForm.GridStockItems.EnableUpdate()
   MainForm.GridStockVouchers.EnableUpdate()
RETURN

STATIC PROCEDURE BindVirtualGridRows( hResult )
   DisableVirtualGridUpdates()

   MainForm.GridVouchers.ItemCount := 0
   MainForm.GridAllVouchers.ItemCount := 0
   MainForm.GridLedgers.ItemCount := 0
   MainForm.GridStockItems.ItemCount := 0
   MainForm.GridStockVouchers.ItemCount := 0

   aVoucherRows := hResult[ "vouchers" ]
   aAllVoucherRows := hResult[ "allvouchers" ]
   aLedgerRows := hResult[ "ledgers" ]
   aStockItemRows := hResult[ "stock" ]
   aStockVoucherRows := hResult[ "inventory" ]

   MainForm.GridVouchers.ItemCount := Len( aVoucherRows )
   MainForm.GridAllVouchers.ItemCount := Len( aAllVoucherRows )
   MainForm.GridLedgers.ItemCount := Len( aLedgerRows )
   MainForm.GridStockItems.ItemCount := Len( aStockItemRows )
   MainForm.GridStockVouchers.ItemCount := Len( aStockVoucherRows )

   IF Len( aVoucherRows ) > 0
      MainForm.GridVouchers.Value := 1
   ENDIF
   IF Len( aAllVoucherRows ) > 0
      MainForm.GridAllVouchers.Value := 1
   ENDIF
   IF Len( aLedgerRows ) > 0
      MainForm.GridLedgers.Value := 1
   ENDIF
   IF Len( aStockItemRows ) > 0
      MainForm.GridStockItems.Value := 1
   ENDIF
   IF Len( aStockVoucherRows ) > 0
      MainForm.GridStockVouchers.Value := 1
   ENDIF

   EnableVirtualGridUpdates()
RETURN

STATIC PROCEDURE QueryVouchers()
   This.QueryData := ""
   IF This.QueryRowIndex >= 1 .AND. This.QueryRowIndex <= Len( aVoucherRows ) .AND. ;
      This.QueryColIndex >= 1 .AND. This.QueryColIndex <= Len( aVoucherRows[ This.QueryRowIndex ] )
      This.QueryData := aVoucherRows[ This.QueryRowIndex, This.QueryColIndex ]
   ENDIF
RETURN

STATIC PROCEDURE QueryAllVouchers()
   This.QueryData := ""
   IF This.QueryRowIndex >= 1 .AND. This.QueryRowIndex <= Len( aAllVoucherRows ) .AND. ;
      This.QueryColIndex >= 1 .AND. This.QueryColIndex <= Len( aAllVoucherRows[ This.QueryRowIndex ] )
      This.QueryData := aAllVoucherRows[ This.QueryRowIndex, This.QueryColIndex ]
   ENDIF
RETURN

STATIC PROCEDURE QueryLedgers()
   This.QueryData := ""
   IF This.QueryRowIndex >= 1 .AND. This.QueryRowIndex <= Len( aLedgerRows ) .AND. ;
      This.QueryColIndex >= 1 .AND. This.QueryColIndex <= Len( aLedgerRows[ This.QueryRowIndex ] )
      This.QueryData := aLedgerRows[ This.QueryRowIndex, This.QueryColIndex ]
   ENDIF
RETURN

STATIC PROCEDURE QueryStockItems()
   This.QueryData := ""
   IF This.QueryRowIndex >= 1 .AND. This.QueryRowIndex <= Len( aStockItemRows ) .AND. ;
      This.QueryColIndex >= 1 .AND. This.QueryColIndex <= Len( aStockItemRows[ This.QueryRowIndex ] )
      This.QueryData := aStockItemRows[ This.QueryRowIndex, This.QueryColIndex ]
   ENDIF
RETURN

STATIC PROCEDURE QueryStockVouchers()
   This.QueryData := ""
   IF This.QueryRowIndex >= 1 .AND. This.QueryRowIndex <= Len( aStockVoucherRows ) .AND. ;
      This.QueryColIndex >= 1 .AND. This.QueryColIndex <= Len( aStockVoucherRows[ This.QueryRowIndex ] )
      This.QueryData := aStockVoucherRows[ This.QueryRowIndex, This.QueryColIndex ]
   ENDIF
RETURN

STATIC PROCEDURE RequestCancel()
   IF s_lBusy
      s_lCancel := .T.
      MainForm.StatusBar.Item( 1 ) := "Cancellation requested..."
      LogMessage( "Cancellation requested; stopping the current request." )
   ENDIF
RETURN

STATIC PROCEDURE ChunkModeChanged()
   IF IsControlDefined( TxtChunkSize, MainForm )
      MainForm.TxtChunkSize.Enabled := ! s_lBusy .AND. MainForm.CmbChunk.Value == 1
      MainForm.LblChunkUnit.Enabled := MainForm.CmbChunk.Value == 1
   ENDIF
RETURN

STATIC PROCEDURE RequestExit()
   IF s_lBusy
      MsgExclamation( "Cancel the current load before exiting.", APP_TITLE )
      RETURN
   ENDIF
   MainForm.Release
RETURN

STATIC PROCEDURE ChooseFolder()
   LOCAL cFolder := GetFolder( "Select export folder", MainForm.TxtFolder.Value )
   IF ! Empty( cFolder )
      MainForm.TxtFolder.Value := cFolder
   ENDIF
RETURN

STATIC PROCEDURE ExportAll()
   LOCAL hResult
   IF Len( s_hBundle ) == 0 .OR. ! hb_HHasKey( s_hBundle, "vouchers" )
      MsgExclamation( "Load data before exporting.", APP_TITLE )
      RETURN
   ENDIF
   hResult := TallyExportCsv( s_hBundle, AllTrim( MainForm.TxtFolder.Value ), MainForm.ChkOverwrite.Value )
   IF hResult[ "ok" ]
      LogMessage( "Exported five CSV files to " + hResult[ "folder" ] )
      MainForm.StatusBar.Item( 1 ) := "Export completed"
      MsgInfo( "All CSV files were exported to:" + Chr(13) + Chr(10) + hResult[ "folder" ], APP_TITLE )
   ELSE
      LogMessage( "Export failed: " + hResult[ "error" ] )
      MsgStop( hResult[ "error" ], APP_TITLE )
   ENDIF
RETURN

STATIC PROCEDURE ClearResults()
   s_hBundle := {=>}
   DisableVirtualGridUpdates()
   MainForm.GridVouchers.ItemCount := 0
   MainForm.GridAllVouchers.ItemCount := 0
   MainForm.GridLedgers.ItemCount := 0
   MainForm.GridStockItems.ItemCount := 0
   MainForm.GridStockVouchers.ItemCount := 0
   aVoucherRows := {}
   aAllVoucherRows := {}
   aLedgerRows := {}
   aStockItemRows := {}
   aStockVoucherRows := {}
   EnableVirtualGridUpdates()
   ResetSummary()
   MainForm.LblSummary.Value := "No data loaded"
   MainForm.TxtDetected.Value := ""
   LogMessage( "Results cleared." )
RETURN

STATIC PROCEDURE UpdateSummary( hResult )
   LOCAL aVoucherTotals := SummarizeRows( hResult[ "vouchers" ] )
   LOCAL aAllVoucherTotals := SummarizeRows( hResult[ "allvouchers" ] )

   MainForm.ValCountVouchers.Value := FormatCount( Len( hResult[ "vouchers" ] ) )
   MainForm.ValCountAllVouchers.Value := FormatCount( Len( hResult[ "allvouchers" ] ) )
   MainForm.ValCountLedgers.Value := FormatCount( Len( hResult[ "ledgers" ] ) )
   MainForm.ValCountStock.Value := FormatCount( Len( hResult[ "stock" ] ) )
   MainForm.ValCountInventory.Value := FormatCount( Len( hResult[ "inventory" ] ) )

   MainForm.ValVoucherAmount.Value := FormatSummaryAmount( aVoucherTotals[ 1 ] )
   MainForm.ValVoucherDebit.Value := FormatSummaryAmount( aVoucherTotals[ 2 ] )
   MainForm.ValVoucherCredit.Value := FormatSummaryAmount( aVoucherTotals[ 3 ] )
   MainForm.ValVoucherBalance.Value := FormatSummaryAmount( aVoucherTotals[ 2 ] - aVoucherTotals[ 3 ] )
   MainForm.ValAllVoucherAmount.Value := FormatSummaryAmount( aAllVoucherTotals[ 1 ] )
   MainForm.ValAllVoucherDebit.Value := FormatSummaryAmount( aAllVoucherTotals[ 2 ] )
   MainForm.ValAllVoucherCredit.Value := FormatSummaryAmount( aAllVoucherTotals[ 3 ] )
   MainForm.ValAllVoucherBalance.Value := FormatSummaryAmount( aAllVoucherTotals[ 2 ] - aAllVoucherTotals[ 3 ] )
RETURN

STATIC PROCEDURE ResetSummary()
   MainForm.ValCountVouchers.Value := "0"
   MainForm.ValCountAllVouchers.Value := "0"
   MainForm.ValCountLedgers.Value := "0"
   MainForm.ValCountStock.Value := "0"
   MainForm.ValCountInventory.Value := "0"
   MainForm.ValVoucherAmount.Value := "0.00"
   MainForm.ValVoucherDebit.Value := "0.00"
   MainForm.ValVoucherCredit.Value := "0.00"
   MainForm.ValVoucherBalance.Value := "0.00"
   MainForm.ValAllVoucherAmount.Value := "0.00"
   MainForm.ValAllVoucherDebit.Value := "0.00"
   MainForm.ValAllVoucherCredit.Value := "0.00"
   MainForm.ValAllVoucherBalance.Value := "0.00"
RETURN

STATIC FUNCTION SummarizeRows( aRows )
   LOCAL aTotals := { 0.0, 0.0, 0.0 }, aRow, nRow := 0
   FOR EACH aRow IN aRows
      nRow++
      IF nRow % 200 == 0; DO EVENTS; ENDIF
      IF Len( aRow ) >= 10
         aTotals[ 1 ] += SummaryNumber( aRow[ 7 ] )
         aTotals[ 2 ] += SummaryNumber( aRow[ 9 ] )
         aTotals[ 3 ] += SummaryNumber( aRow[ 10 ] )
      ENDIF
   NEXT
RETURN aTotals

STATIC FUNCTION SummaryNumber( xValue )
RETURN Val( StrTran( AllTrim( hb_CStr( xValue ) ), ",", "" ) )

STATIC FUNCTION FormatCount( nValue )
RETURN LTrim( Transform( nValue, "999,999,999,999" ) )

STATIC FUNCTION FormatSummaryAmount( nValue )
   IF Abs( nValue ) < 0.0000001
      nValue := 0
   ENDIF
RETURN LTrim( Transform( nValue, "999,999,999,999,999.99" ) )

STATIC PROCEDURE ShowAbout()
   DEFINE WINDOW AboutForm ;
      AT 0, 0 ;
      WIDTH 916 ;
      HEIGHT 455 ;
      TITLE "About " + APP_TITLE ;
      MODAL ;
      NOSIZE

      @ 0, 0 IMAGE ImgAboutSplash PICTURE "SPLASH" WIDTH 900 HEIGHT 300 STRETCH
      @ 312, 20 LABEL LblAboutTitle VALUE APP_TITLE + " " + APP_VERSION WIDTH 860 HEIGHT 24 CENTERALIGN BOLD
      @ 338, 20 LABEL LblAboutDetails ;
         VALUE "Native HMG/Harbour exporter using WinHTTP, MSXML and TDL-injected exports." ;
         WIDTH 860 HEIGHT 24 CENTERALIGN
      @ 364, 20 LABEL LblAboutSource ;
         VALUE PROJECT_URL ;
         WIDTH 860 HEIGHT 24 CENTERALIGN ;
         FONT "Segoe UI" SIZE 9 UNDERLINE ;
         FONTCOLOR { 0, 102, 204 } ;
         TOOLTIP "Open the HMG source folder on GitHub" ;
         ACTION ShellExecute( 0, "open", PROJECT_URL, NIL, NIL, 1 )
      @ 395, 400 BUTTON BtnAboutClose CAPTION "Close" WIDTH 100 HEIGHT 28 ACTION AboutForm.Release
   END WINDOW

   CENTER WINDOW AboutForm
   ACTIVATE WINDOW AboutForm
RETURN

STATIC PROCEDURE LogMessage( cMessage )
   LOCAL cLine := "[" + Time() + "] " + cMessage
   IF IsWindowDefined( MainForm )
      MainForm.EdtLog.Value := MainForm.EdtLog.Value + iif( Empty( MainForm.EdtLog.Value ), "", Chr(13) + Chr(10) ) + cLine
      MainForm.EdtLog.CaretPos := Len( MainForm.EdtLog.Value )
      DO EVENTS
   ENDIF
RETURN

STATIC FUNCTION NToC( nValue )
RETURN LTrim( Str( nValue ) )

