@echo off
"C:\Program Files (x86)\WinSCP\winscp.com" /command "option batch abort" "option confirm off" "open ftp://u210385038.cocheriatorres.com.ar:SalasCT1234*@151.106.104.104" "put C:\temp\datoshgg.txt /public_html/servicios/" "exit"
