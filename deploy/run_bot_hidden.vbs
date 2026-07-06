' Launch the bot restart-loop with NO visible console window (window style 0).
' This is what the "CatalogBot" scheduled task runs at logon.
Set sh = CreateObject("WScript.Shell")
sh.Run """C:\Users\mans-PK\Documents\cloude local\catalog-bot\deploy\run_bot_loop.cmd""", 0, False
