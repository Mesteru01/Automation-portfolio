; NOTICE: REDACTED LEGACY IMPLEMENTATION
; Sensitive plant, organizational, warehouse and price values are replaced with "****".
; Original action order and pauses are preserved; this demonstration copy is not runnable.
; Historical portfolio reference only.

; ==========================================
; PAUSE SUPPORT
; ESC = Pause/Resume
; ==========================================

Global $g_Paused = False

HotKeySet("{ESC}", "TogglePause")

Func TogglePause()
    $g_Paused = Not $g_Paused

    While $g_Paused
        ToolTip("SCRIPT PAUSED - Press ESC to Resume", 0, 0)
        Sleep(100)
    WEnd

    ToolTip("")
EndFunc

Func PSleep($iMilliseconds)

    Local $iElapsed = 0

    While $iElapsed < $iMilliseconds

        Sleep(100)

        While $g_Paused
            Sleep(100)
        WEnd

        $iElapsed += 100

    WEnd

EndFunc

PSleep (5000)
MouseClick ("left", 90, 270, 2)  ;1) Switches to the model interface
PSleep (1000)
MouseClick ("left", 60, 110, 1)  ;2)Switches to the list of tabs (only applicable to first plant, so all vertriebs are there)
PSleep (1000)
Send ("{ENTER 1}")
PSleep (1000)
Send ("{ENTER 1}") ; 3)Switches to all tabs (only applicable to first plant, so Zusatzdaten and Klassifizierung need to be completed)
PSleep (1000)
MouseClick ("left", 60, 110, 1)
PSleep (1000)
MouseClick ("left", 150, 255, 1)
PSleep (1000)
Send( "^a" );Select all in prima casuta DE
PSleep (15000); Timp de copiere din excel/PLM
Send("^v"); Copiaza de unde vreau eu
PSleep (1000)
MouseClick ("left", 150, 275, 1);Select in casuta RO
PSleep (1000)
Send( "^a" );Select all in casuta
PSleep (1000)
Send("^v"); Copiaza de unde vreau eu
PSleep (1000)
MouseClick ("left", 150, 295, 1);Select in casuta EN
PSleep (1000)
Send( "^a" );Select all
PSleep (1000)
Send("^v"); Copiaza de unde vreau eu
PSleep (1000)
MouseClick ("left", 150, 315, 1);Select all in casuta FR
PSleep (1000)
Send( "^a" );Select all in casuta
PSleep (1000)
Send("^v"); Copiaza de unde vreau eu
PSleep (1000)
MouseClick ("left", 150, 335, 1);Select all in casuta ES
PSleep (1000);number copied
Send( "^a" );Select all
PSleep (1000)
Send("^v"); Copiaza de unde vreau eu
PSleep (1000)

MouseClick ("left", 125, 115, 1)
PSleep (1000)
Send ("{ENTER 1}")
PSleep (1000) ; 5)Switches to all tabs (only applicable to first plant, so Zusatzdaten and Klassifizierung need to be completed)
Send ("{ENTER 1}")
PSleep (20000) ;6)Fill Klassifizierung, pregatire lista lunga in excel
MouseClick ("left", 55, 115, 1)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
Send( "^y" ); Control Y ca sa selectez totul in SAP pentru copiere
PSleep (800)
MouseClickDrag ("left", 200, 190, 100, 190)
PSleep (800)
Send( "^c" )
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (5000) ;Finishes first plant
MouseClick ("left", 170, 170, 1)
PSleep (1000);select the number fieldbox
Send( "^v" )
PSleep (1000);number copied

MouseClick ("left", 80, 115, 1) ;Sichtenauswahl
PSleep (2000)
Send ("{ENTER 1}")
PSleep (1000)
MouseClick ("left", 330, 450, 1)  ;second plant setting
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
MouseClick ("left", 670, 220, 1)
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (3000) ;Finishes second plant
MouseClick ("left", 170, 170, 1)
PSleep (1000);select the number fieldbox
Send( "^v" )
PSleep (1000);number copied

MouseClick ("left", 80, 115, 1) ;Sichtenauswahl
PSleep (2000)
Send ("{ENTER 1}")
PSleep (1000)
MouseClick ("left", 330, 450, 1)  ;third plant setting
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
MouseClick ("left", 670, 220, 1)
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (3000) ;Finishes third plant
MouseClick ("left", 170, 170, 1)
PSleep (1000);select the number fieldbox
Send( "^v" )
PSleep (1000);number copied

MouseClick ("left", 80, 115, 1) ;Sichtenauswahl
PSleep (2000)
Send ("{ENTER 1}")
PSleep (1000)
MouseClick ("left", 330, 450, 1)  ;fourth plant setting
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
MouseClick ("left", 670, 220, 1)
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (800)
Send ("{ENTER 1}")
PSleep (3000) ;Finishes fourth plant
MouseClick ("left", 170, 170, 1)
PSleep (1000);select the number fieldbox
Send( "^v" )
PSleep (1000);number copied

MouseClick ("left", 80, 115, 1) ;Sichtenauswahl
PSleep (1000)
MouseClick ("left", 330, 390, 1) ;Vertriebstext
PSleep (1000)
MouseClick ("left", 330, 430, 1) ;Aubenhandel Import
PSleep (1000)
MouseClick ("left", 330, 450, 1) ;Einkaufsbestelltext
PSleep (1000)
Send ("{ENTER 1}")
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (2000)
MouseClick ("left", 670, 220, 1) ;fifth plant setting Werk Vorlage
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (2000)
MouseClick ("left", 350, 285, 1)  ;fifth plant setting Verkauforg.
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (2000)
MouseClick ("left", 670, 285, 1)  ;fifth plant setting Verkauforg. Vorlage
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (2000)
MouseClick ("left", 340, 330, 1)  ;fifth plant setting Laggernummer, Check COORDINATES
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (2000)
MouseClick ("left", 670, 330, 1)  ;fifth plant setting Laggernummer Vorlage
PSleep (1000)
Send( "^a" )
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (1000)
Send("****")
PSleep (2000)
Send ("{ENTER 1}") ; Vertrieb 1
PSleep (800)
Send ("{ENTER 1}") ; Vertrieb 1 Sare peste data expirarii
PSleep (800)
Send ("{ENTER 1}") ; Vertrieb 2
PSleep (800)
Send ("{ENTER 1}") ;Vertrieb allg/werk
PSleep (800)
Send ("{ENTER 1}"); Aubenhandel Export
PSleep (800)
Send ("{ENTER 1}") ;Vertriebstext
PSleep (1000)
MouseClick ("left", 360, 150, 1); spre Einkauf
PSleep (1000)
Send ("{ENTER 1}") ;Einkauf
PSleep (1000)
Send ("{ENTER 1}") ; Aubenhandel Import
PSleep (1000)
Send ("{ENTER 1}"); Einkaufsbestelltext
PSleep (1000)
MouseClick ("left", 400, 150, 1); Spre Disposition 1
PSleep (1000)
Send ("{ENTER 1}");  Disposition 1
PSleep (800)
Send ("{ENTER 1}");  Disposition 2
PSleep (800)
Send ("{ENTER 1}");  Disposition 3
PSleep (800)
Send ("{ENTER 1}");  Disposition 4
PSleep (800)
Send ("{ENTER 1}"); FertiHilfsmittel
PSleep (800)
Send ("{ENTER 1}"); Werksdaten/lagerung 1
PSleep (800)
Send ("{ENTER 1}"); Werksdaten/lagerung 2
PSleep (800)
Send ("{ENTER 1}"); Lagerverwaltung 1
PSleep (800)
Send ("{ENTER 1}");  Lagerverwaltung 2
PSleep (800)
Send ("{ENTER 1}");  Buchaltung 1
PSleep (800)
Send ("{ENTER 1}");  Buchaltung 2
PSleep (800)
Send ("{ENTER 1}");  Kalkulation 1
PSleep (800)
Send ("{ENTER 1}");  Kalkulation 2
PSleep (800)
Send ("{ENTER 1}");  Confirmation screen
PSleep (1000) ;Finished fifth plant; copied everything
MouseClick ("left", 315, 50, 1)  ;Exit button SAP goes to VK31

PSleep (2000)
MouseClick ("left", 80, 500, 2)  ;Switches to the model interface for VK31
PSleep (1000)
MouseClick ("left", 20, 140, 1)  ;Expands the preise list
PSleep (1000)
MouseClick ("left", 100, 160, 2)  ;Switches to table for materialpreis
PSleep (1000)
MouseClick ("left", 240, 190, 1)  ;Expands the table for prices
PSleep (1000)
MouseClick ("left", 410, 150, 1)  ;Verkaufsorganisation
PSleep (800)
Send( "^a" );Select Verkaufsorganisation in case it is already filled in
PSleep (800)
Send ("{DELETE}");Presses delete to delete if filled in
PSleep (800)
Send("{SPACE}");Presses space for Verkaufsorganisation
PSleep (800)
MouseClick ("left", 420, 160, 1)  ;Verkaufsorganisation Check coordinates
PSleep (800)
MouseClick ("left", 420, 160, 1)  ;Vertriebsweg
PSleep (800)
Send( "^a" );Select Vertriebsweg in case it is already filled in
PSleep (800)
Send("****")
PSleep (800)
Send("****")
PSleep (800)
MouseClick ("left", 240, 250, 1)  ;Konditionsart
PSleep (800)
Send("{SPACE}");Presses space for PR00 option
PSleep (800)
MouseClick ("left", 250, 275, 1)  ; Selects PR00
PSleep (800)
MouseClick ("left", 300, 250, 1)  ; Selects Material
PSleep (800)
Send("^v"); Copies SAP Material
PSleep (800)
MouseClick ("left", 600, 250, 1)  ; Selects Price
PSleep (800)
Send("****")
PSleep (800)
Send("****")
PSleep (800)
Send("****")
PSleep (800)
Send("****")
PSleep (800)
MouseClick ("left", 720, 250, 1)  ; Selects Currency
PSleep (800)
Send("{SPACE}");Presses space for EUR
PSleep (800)
MouseClick ("left", 720, 275, 1)  ; Selects EUR
PSleep (800)
MouseClick ("left", 230, 50, 1)  ; Selects Save
PSleep (800)
MouseClick ("left", 320, 50, 1)  ; Selects Exit
PSleep (5000)

MouseClick ("left", 200, 480, 2)  ;1) Switches to the model interface for ME11
PSleep (1000)
Send ("{ENTER 1}")
PSleep (1000)
Send ("{ENTER 1}")
PSleep (1000)
MouseClick ("left", 200, 340, 1)  ;1) Click on Normalmenge
PSleep (1000)
Send ("{1}")
PSleep (1000)
MouseClick ("left", 200, 540, 1)  ;1) Click on Nettopreis
PSleep (800)
Send("****")
PSleep (800)
Send("****")
PSleep (800)
Send("****")
PSleep (800)
Send("****")
PSleep (800)
MouseClick ("left", 200, 110, 1)  ;1) Click on Konditionen
PSleep (1000)
MouseClick ("left", 530, 280, 1)  ;1) Click on Gültig bis
PSleep (1000)
Send( "^a" );Select all in SAP material
PSleep (1000)
Send("{SPACE}")
PSleep (1000)
MouseClick ("left", 550, 300, 1)  ;1) Click on suggested Gültig bis
PSleep (1000)
MouseClick ("left", 230, 50, 1)  ;1) Click on Save
PSleep (1000)
