#Requires AutoHotkey v2.0+
#Include SerialPort.ahk

port := SerialPort("COM4", 9600)

A_TrayMenu.Add("Force Send", (*) => SendData())

SetTimer(SendData, 15000)
SetTimer(SendData, -500)

SendData() {
    chars := "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
    RandChar() => SubStr(chars, Random(1, StrLen(chars)), 1)

    timestamp := "[" FormatTime(, "yyyy-MM-dd HH:mm:ss") "]"

    srnmr := ""
    loop 5
        srnmr .= RandChar()
    srnmr .= Random(0, 9) . Random(0, 9) . RandChar() . Random(0, 9) . Random(0, 9)

    depot := Format("{:02}", Random(0, 84))

    port.Write("`n" . timestamp . " srnmr: " . srnmr . "\nmdnmr: CT60\ndepot: " . depot . "\n")
}