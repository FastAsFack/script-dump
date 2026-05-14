#Requires AutoHotkey v2.0+
#Include SerialPort.ahk

port := ""

g := Gui(, "Serial Sender")
g.OnEvent("Close", (*) => ExitApp())
g.SetFont("s10", "Segoe UI")

; --- top bar ---
g.Add("Text", "x10 y13 w40", "Port:")
portDrop := g.Add("DropDownList", "x55 y10 w100")

g.Add("Text", "x165 y13 w35", "Baud:")
baudDrop := g.Add("DropDownList", "x205 y10 w90", ["9600", "19200", "38400", "57600", "115200"])
baudDrop.Value := 1

connectBtn := g.Add("Button", "x305 y8 w90", "Connect")
connectBtn.OnEvent("Click", ToggleConnect)

g.Add("Button", "x403 y8 w90", "Refresh").OnEvent("Click", (*) => RefreshPorts())

; --- log output ---
logBox := g.Add("Edit", "x10 y45 w483 h255 ReadOnly -Wrap +HScroll")
g.SetFont("s10", "Courier New")
logBox.SetFont("s10", "Courier New")
g.SetFont("s10", "Segoe UI")

; --- presets ---
g.Add("Text", "x10 y313 w55 h25", "Presets:")
g.Add("Button", "x70 y308 w140 h28", "Random Scan Data").OnEvent("Click", (*) => SendPreset_RandomScan())
g.Add("Button", "x218 y308 w100 h28", "Timestamp").OnEvent("Click", (*) => SendPreset_Timestamp())
g.Add("Button", "x326 y308 w80 h28", "Ping").OnEvent("Click", (*) => FillInput("PING"))
g.Add("Button", "x414 y308 w80 h28", "Status").OnEvent("Click", (*) => FillInput("STATUS"))

; --- input row ---
inputBox := g.Add("Edit", "x10 y348 w383 h28")
g.Add("Button", "x401 y346 w93 Default", "Send").OnEvent("Click", DoSend)

g.Show("w505 h388")
RefreshPorts()

; --- preset generators ---

; Generates the full scan data format matching com-testing.ahk
SendPreset_RandomScan(*) {
    chars := "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"
    RandChar() => SubStr(chars, Random(1, StrLen(chars)), 1)

    timestamp := "[" FormatTime(, "yyyy-MM-dd HH:mm:ss") "]"

    srnmr := ""
    loop 5
        srnmr .= RandChar()
    srnmr .= Random(0, 9) . Random(0, 9) . RandChar() . Random(0, 9) . Random(0, 9)

    depot := Format("{:02}", Random(0, 84))

    FillInput(timestamp . " srnmr: " . srnmr . "\nmdnmr: CT60\ndepot: " . depot . "\n")
}

; Fills the input with the current timestamp
SendPreset_Timestamp(*) {
    FillInput("[" FormatTime(, "yyyy-MM-dd HH:mm:ss") "]")
}

; Puts text into the input box ready to send
FillInput(text) {
    global inputBox
    inputBox.Value := text
    inputBox.Focus()
}

; --- core functions ---

RefreshPorts() {
    global portDrop
    ports := []
    try loop reg "HKLM\HARDWARE\DEVICEMAP\SERIALCOMM"
        ports.Push(RegRead())

    loop ports.Length - 1
        loop ports.Length - A_Index {
            n1 := Integer(RegExReplace(ports[A_Index], "\D"))
            n2 := Integer(RegExReplace(ports[A_Index + 1], "\D"))
            if n1 > n2 {
                tmp := ports[A_Index]
                ports[A_Index] := ports[A_Index + 1]
                ports[A_Index + 1] := tmp
            }
        }

    portDrop.Delete()
    for p in ports
        portDrop.Add([p])
    if ports.Length
        portDrop.Value := 1
}

ToggleConnect(*) {
    global port, portDrop, baudDrop, connectBtn
    if port != "" {
        port.Close()
        port := ""
        connectBtn.Text := "Connect"
        Log("Disconnected.`n")
        return
    }
    if portDrop.Value = 0 {
        MsgBox "No COM port selected."
        return
    }
    try {
        port := SerialPort(portDrop.Text, Integer(baudDrop.Text))
        connectBtn.Text := "Disconnect"
        Log("Connected to " portDrop.Text " at " baudDrop.Text " baud.`n")
    } catch as e {
        MsgBox "Failed to connect:`n" e.Message
    }
}

DoSend(*) {
    global port, inputBox
    if port = "" {
        MsgBox "Not connected."
        return
    }
    data := inputBox.Value
    if data = ""
        return
    port.Write(data "`n")
    Log("> " data "`n")
    inputBox.Value := ""
}

Log(text) {
    global logBox
    logBox.Value .= text
    SendMessage(0x115, 7, 0, logBox)  ; WM_VSCROLL SB_BOTTOM
}