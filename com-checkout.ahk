#Requires AutoHotkey v2.0+
#SingleInstance Force
#Include SerialPort.ahk

CONNECTION_PASSWORD := "admin"   ; change this to whatever you want
INI_PATH := A_ScriptDir "\com-checkout.ini"
DATA_PATH := A_ScriptDir "\com-checkout-data.csv"

port := ""
rxBuffer := ""
allData := []
srnmrSet := Map()   ; srnmr -> true, used for duplicate detection
pendingQueue := []  ; scans waiting for employee input
promptOpen := false
portsList := []   ; kept in sync with portDrop for INI lookup
autoSaveInterval := 0    ; minutes between auto-saves (0 = off)
startFresh := false
searchText := ""
lvAll := ""         ; ListView for all checkouts
lvActive := ""      ; ListView for active checkouts
lvScanner := ""     ; ListView for scanner-centric view

; =========================================================================
; Main window — clean, no connection controls visible
; =========================================================================

g := Gui(, "Serial Checkout")
g.OnEvent("Close", OnClose)
g.SetFont("s10", "Segoe UI")

; --- menu bar ---
settingsMenu := Menu()
settingsMenu.Add("Connection...", OpenConnectionDialog)
settingsMenu.Add("Options...", OpenOptionsDialog)
mb := MenuBar()
mb.Add("Settings", settingsMenu)
g.MenuBar := mb

; --- search bar ---
g.Add("Text", "x10 y10 w60", "Search:")
searchBox := g.Add("Edit", "x75 y7 w400 h24")
searchBox.OnEvent("Change", OnSearchChange)

; --- tab control with 3 listviews ---
tc := g.Add("Tab3", "x10 y38 w720 h382", ["All Checkouts", "Active Checkouts", "By Scanner"])

; Tab 1: All Checkouts (chronological, all entries)
lvAll := g.Add("ListView", "x10 y60 w720 h360 +LV0x10020", ["Timestamp", "Serial number", "Model", "depot", "Employee ID", "Phone", "Type"])
lvAll.ModifyCol(1, 145)
lvAll.ModifyCol(2, 120)
lvAll.ModifyCol(3, 80)
lvAll.ModifyCol(4, 55)
lvAll.ModifyCol(5, 100)
lvAll.ModifyCol(6, 100)
lvAll.ModifyCol(7, 75)
lvAll.OnEvent("ContextMenu", (ctrl, row, isRightClick, x, y) => ShowRowMenu(ctrl, row, isRightClick, x, y, 1))

; Tab 2: Active Checkouts (only unclosed)
tc.UseTab(2)
lvActive := g.Add("ListView", "x10 y60 w720 h360 +LV0x10020", ["Timestamp", "Serial number", "Model", "depot", "Employee ID", "Phone", "Duration"])
lvActive.ModifyCol(1, 145)
lvActive.ModifyCol(2, 120)
lvActive.ModifyCol(3, 80)
lvActive.ModifyCol(4, 55)
lvActive.ModifyCol(5, 100)
lvActive.ModifyCol(6, 100)
lvActive.ModifyCol(7, 75)
lvActive.OnEvent("ContextMenu", (ctrl, row, isRightClick, x, y) => ShowRowMenu(ctrl, row, isRightClick, x, y, 2))

; Tab 3: Scanner-Centric (grouped by scanner)
tc.UseTab(3)
lvScanner := g.Add("ListView", "x10 y60 w720 h360 +LV0x10020", ["Timestamp", "Serial number", "Model", "depot", "Employee ID", "Phone", "Type"])
lvScanner.ModifyCol(1, 145)
lvScanner.ModifyCol(2, 120)
lvScanner.ModifyCol(3, 80)
lvScanner.ModifyCol(4, 55)
lvScanner.ModifyCol(5, 100)
lvScanner.ModifyCol(6, 100)
lvScanner.ModifyCol(7, 75)
lvScanner.OnEvent("ContextMenu", (ctrl, row, isRightClick, x, y) => ShowRowMenu(ctrl, row, isRightClick, x, y, 3))

; Return to normal position for buttons/status
tc.UseTab()

; --- action row ---
g.Add("Button", "x10 y428 w120 h26", "Export Excel").OnEvent("Click", ExportExcel)
g.Add("Button", "x138 y428 w80 h26", "Clear").OnEvent("Click", ClearAll)
balanceLabel := g.Add("Text", "x228 y432 w490 h20", "In: 0  |  Out: 0  |  Balanced")

; --- status bar ---
g.Add("Text", "x0 y460 w740 h2 0x10")
statusBar := g.Add("Text", "x10 y465 w720 h20", "● Not connected.")
statusBar.SetFont("cCC0000 s10")

g.Show("w740 h491")

; =========================================================================
; Connection dialog — hidden at startup, shown via Settings menu + password
; =========================================================================

connDlg := Gui("+Owner" g.Hwnd, "Connection Settings")
connDlg.OnEvent("Close", (*) => connDlg.Hide())
connDlg.SetFont("s10", "Segoe UI")

connDlg.Add("Text", "x10 y15 w35", "Port:")
portDrop := connDlg.Add("DropDownList", "x48 y12 w110")

connDlg.Add("Text", "x170 y15 w38", "Baud:")
baudDrop := connDlg.Add("DropDownList", "x211 y12 w95", ["9600", "19200", "38400", "57600", "115200"])
baudDrop.Value := 1

connectBtn := connDlg.Add("Button", "x318 y10 w95 h26", "Connect")
connectBtn.OnEvent("Click", ToggleConnect)

connDlg.Add("Button", "x420 y10 w80 h26", "Refresh").OnEvent("Click", (*) => RefreshPorts())

statusDot := connDlg.Add("Text", "x10 y46 w490 h20", "● Disconnected")
statusDot.SetFont("cCC0000 s10")

RefreshPorts()
LoadSettings()
AutoConnect()
if !startFresh
    LoadData()
ApplyAutoSave()
SetTimer(ReadPort, 100)

; =========================================================================
; Settings menu handler
; =========================================================================

OnSearchChange(GuiCtrlObj, Info) {
    global searchText
    searchText := GuiCtrlObj.Value
    RefreshAllViews()
}

OpenConnectionDialog(*) {
    global g, connDlg, CONNECTION_PASSWORD

    d := Gui("+Owner" g.Hwnd " +AlwaysOnTop", "Connection Settings")
    d.SetFont("s10", "Segoe UI")
    d.Add("Text", "x10 y14 w210", "Enter password to continue:")
    pwField := d.Add("Edit", "x10 y36 w210 h24 +Password")
    okBtn := d.Add("Button", "x10 y70 w100 h26 +Default", "OK")
    cancelBtn := d.Add("Button", "x120 y70 w100 h26", "Cancel")

    doOK(*) {
        pw := pwField.Value
        d.Destroy()
        if pw = CONNECTION_PASSWORD
            connDlg.Show("w510 h72")
        else
            MsgBox "Incorrect password.", "Access Denied", "Icon!"
    }

    d.OnEvent("Close", (*) => d.Destroy())
    cancelBtn.OnEvent("Click", (*) => d.Destroy())
    okBtn.OnEvent("Click", doOK)

    d.Show("w230 h108")
    pwField.Focus()
}

OpenOptionsDialog(*) {
    global g, INI_PATH, autoSaveInterval, startFresh

    static intervalValues := [0, 1, 5, 10, 30]
    static intervalLabels := ["Off", "1 minute", "5 minutes", "10 minutes", "30 minutes"]

    d := Gui("+Owner" g.Hwnd " +AlwaysOnTop", "Options")
    d.SetFont("s10", "Segoe UI")

    d.Add("Text", "x10 y14 w130", "Auto-save interval:")
    intervalDrop := d.Add("DropDownList", "x145 y11 w130", intervalLabels)
    selectedIdx := 1
    for i, v in intervalValues
        if v = autoSaveInterval {
            selectedIdx := i
            break
        }
    intervalDrop.Value := selectedIdx

    freshCheck := d.Add("Checkbox", "x10 y48 w360 h22", "Start fresh on launch (don't reload last session)")
    freshCheck.Value := startFresh ? 1 : 0

    okBtn := d.Add("Button", "x10 y82 w100 h26 +Default", "OK")
    cancelBtn := d.Add("Button", "x120 y82 w100 h26", "Cancel")

    doOK(*) {
        autoSaveInterval := intervalValues[intervalDrop.Value]
        startFresh := freshCheck.Value = 1
        IniWrite(autoSaveInterval, INI_PATH, "Options", "AutoSaveInterval")
        IniWrite(startFresh ? 1 : 0, INI_PATH, "Options", "StartFresh")
        ApplyAutoSave()
        d.Destroy()
    }

    d.OnEvent("Close", (*) => d.Destroy())
    cancelBtn.OnEvent("Click", (*) => d.Destroy())
    okBtn.OnEvent("Click", doOK)

    d.Show("w385 h120")
}

LoadSettings() {
    global INI_PATH, autoSaveInterval, startFresh
    autoSaveInterval := Integer(IniRead(INI_PATH, "Options", "AutoSaveInterval", "0"))
    startFresh := IniRead(INI_PATH, "Options", "StartFresh", "0") = "1"
}

ApplyAutoSave() {
    global autoSaveInterval
    if autoSaveInterval > 0
        SetTimer(SaveData, autoSaveInterval * 60000)
    else
        SetTimer(SaveData, 0)
}

; =========================================================================
; Serial reading
; =========================================================================

ReadPort() {
    global port, rxBuffer
    if port = ""
        return
    if port.BytesAvailable > 0 {
        rxBuffer .= port.Read()
        while InStr(rxBuffer, "`n") {
            pos := InStr(rxBuffer, "`n")
            line := SubStr(rxBuffer, 1, pos - 1)
            rxBuffer := SubStr(rxBuffer, pos + 1)
            if Trim(line) != ""
                QueueScan(Trim(line))
        }
    }
}

QueueScan(line) {
    global pendingQueue, promptOpen
    if !RegExMatch(line, "^\[(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})\] srnmr: (\w+)\\nmdnmr: (\w+)\\ndepot: (\d+)", &m) {
        MsgBox "A scan was received but could not be read. One or more fields (srnmr, mdnmr, depot) may be missing or in an unexpected format.`n`nRaw data:`n" line, "Scan Parse Error", "Icon!"
        return
    }
    scanData := { timestamp: m[1], srnmr: m[2], mdnmr: m[3], depot: m[4] }
    activeCheckout := LookupActiveCheckout(scanData.srnmr)
    pendingQueue.Push({ scanData: scanData, activeCheckout: activeCheckout })
    if !promptOpen
        ProcessNext()
}

LookupActiveCheckout(srnmr) {
    global allData
    for entry in allData {
        if entry.srnmr = srnmr && entry.scanType = "Scan In" {
            return entry
        }
    }
    return ""
}

ProcessNext() {
    global pendingQueue, promptOpen
    if !pendingQueue.Length
        return
    promptOpen := true
    item := pendingQueue.RemoveAt(1)
    ShowEmployeePrompt(item.scanData, item.activeCheckout)
}

ShowEmployeePrompt(entry, activeCheckout := "") {
    global g

    d := Gui("+Owner" g.Hwnd " +AlwaysOnTop", "Scan Received")
    d.SetFont("s10", "Segoe UI")

    d.SetFont("s10 Bold", "Segoe UI")
    d.Add("Text", "x10 y12 w350", "New scan received")
    d.SetFont("s10 Norm", "Segoe UI")
    d.Add("Text", "x10 y34 w350", "Serial number: " entry.srnmr "     Model: " entry.mdnmr "     depot: " entry.depot)
    d.Add("Text", "x10 y52 w350", "Time:  " entry.timestamp)

    d.Add("Text", "x0  y78 w390 h1 0x10")

    d.Add("Text", "x10 y90  w115", "Employee ID:")
    empField := d.Add("Edit", "x130 y87  w240 h24")

    d.Add("Text", "x10 y120 w115", "Phone:")
    phoneField := d.Add("Edit", "x130 y117 w240 h24 Limit20")

    d.Add("Text", "x10 y152 w115", "Type:")
    scanInRad := d.Add("Radio", "x130 y150 w90", "Scan In")
    scanOutRad := d.Add("Radio", "x225 y150 w90", "Scan Out")

    if activeCheckout != "" {
        empField.Value := activeCheckout.empID
        phoneField.Value := activeCheckout.phone
        scanOutRad.Value := 1
        d.SetFont("s10 Bold c008800", "Segoe UI")
        d.Add("Text", "x10 y175 w350", "✓ Match found - Ready to return")
    } else {
        scanInRad.Value := 1
    }

    okBtn := d.Add("Button", "x130 y195 w110 h28 +Default", "OK")
    cancelBtn := d.Add("Button", "x250 y195 w110 h28", "Cancel")

    doCancel(*) {
        global promptOpen
        d.Destroy()
        promptOpen := false
        ProcessNext()
    }

    doSubmit(*) {
        empID := Trim(empField.Value)
        phone := Trim(phoneField.Value)

        if empID = "" {
            MsgBox "Please enter an Employee ID.", "Missing Field", "Icon! Owner" d.Hwnd
            empField.Focus()
            return
        }
        if !RegExMatch(empID, "^\d+$") {
            MsgBox "Employee ID must contain numbers only, no letters or special characters.", "Invalid Employee ID", "Icon! Owner" d.Hwnd
            empField.Focus()
            return
        }
        if phone = "" {
            MsgBox "Please enter a phone number.", "Missing Field", "Icon! Owner" d.Hwnd
            phoneField.Focus()
            return
        }
        if StrLen(RegExReplace(phone, "\D")) < 10 {
            MsgBox "Phone number must contain at least 10 digits.", "Invalid Phone Number", "Icon! Owner" d.Hwnd
            phoneField.Focus()
            return
        }

        scanType := scanInRad.Value ? "Scan In" : "Scan Out"
        d.Destroy()
        AddEntry(entry, empID, phone, scanType)
    }

    d.OnEvent("Close", doCancel)
    cancelBtn.OnEvent("Click", doCancel)
    okBtn.OnEvent("Click", doSubmit)

    d.Show("w390 h240")
    empField.Focus()
}

AddEntry(entry, empID, phone, scanType) {
    global allData, srnmrSet, lvAll, lvActive, lvScanner, statusBar, promptOpen, portDrop, port, searchText

    if srnmrSet.Has(entry.srnmr) {
        ; Check if this is a return (Scan Out) of an existing checkout
        isReturn := false
        for data in allData {
            if data.srnmr = entry.srnmr && data.scanType = "Scan In" {
                isReturn := true
                break
            }
        }

        if !isReturn {
            msg := "Duplicate srnmr detected!`n`n"
                . "srnmr:   " entry.srnmr "`n"
                . "mdnmr:   " entry.mdnmr "`n"
                . "depot:   " entry.depot "`n`n"
                . "This serial number is already in the list. Add it anyway?"
            result := MsgBox(msg, "Duplicate srnmr", "YesNo Icon!")
            if result = "No" {
                promptOpen := false
                ProcessNext()
                return
            }
        }
    }

    srnmrSet[entry.srnmr] := true
    allData.Push({ timestamp: entry.timestamp, srnmr: entry.srnmr, mdnmr: entry.mdnmr,
        depot: entry.depot, empID: empID, phone: phone, scanType: scanType })

    RefreshAllViews()
    statusBar.Text := "● " allData.Length " checkouts — connected to " portDrop.Text
    UpdateBalance()

    promptOpen := false
    ProcessNext()
}

; =========================================================================
; Excel export
; =========================================================================

ExportExcel(*) {
    global allData, srnmrSet
    if !allData.Length {
        MsgBox "No data to export."
        return
    }
    path := FileSelect("S16", "checkout.xlsx", "Save as Excel", "Excel Files (*.xlsx)")
    if path = ""
        return
    if !RegExMatch(path, "i)\.xlsx$")
        path .= ".xlsx"

    headerColor := 68 + (114 * 256) + (196 * 65536)   ; steel blue
    dupColor := 255 + (204 * 256) + (204 * 65536)   ; light red
    white := 255 + (255 * 256) + (255 * 65536)

    try {
        xl := ComObject("Excel.Application")
        xl.Visible := false
        xl.DisplayAlerts := false
        wb := xl.Workbooks.Add()
        ws := wb.Worksheets(1)
        ws.Name := "Checkouts"

        for i, h in ["Timestamp", "srnmr", "mdnmr", "depot", "Employee ID", "Phone", "Type"] {
            ws.Cells(1, i).Value := h
            ws.Cells(1, i).Font.Bold := true
            ws.Cells(1, i).Interior.Color := headerColor
            ws.Cells(1, i).Font.Color := white
        }

        ; pre-compute per-srnmr occurrence counts for duplicate highlighting
        counts := Map()
        for entry in allData
            counts[entry.srnmr] := counts.Has(entry.srnmr) ? counts[entry.srnmr] + 1 : 1

        row := 2
        for entry in allData {
            ws.Cells(row, 1).Value := entry.timestamp
            ws.Cells(row, 2).Value := entry.srnmr
            ws.Cells(row, 3).Value := entry.mdnmr
            ws.Cells(row, 4).Value := entry.depot
            ws.Cells(row, 5).Value := entry.empID
            ws.Cells(row, 6).Value := entry.phone
            ws.Cells(row, 7).Value := entry.scanType
            if counts[entry.srnmr] > 1
                ws.Cells(row, 1).EntireRow.Interior.Color := dupColor
            row++
        }
        ws.Columns("A:G").AutoFit()

        wb.SaveAs(path, 51)
        wb.Close(false)
        xl.Quit()

        MsgBox "Exported " allData.Length " rows to:`n" path
    } catch as e {
        try xl.Quit()
        MsgBox "Export failed:`n" e.Message "`n`nMake sure Microsoft Excel is installed."
    }
}

; =========================================================================
; Row delete, clear, balance
; =========================================================================

ShowRowMenu(ctrl, rowNum, isRightClick, x, y, viewNum) {
    if rowNum = 0
        return
    m := Menu()
    m.Add("Delete Row", (*) => DeleteRow(rowNum))
    m.Show(x, y)
}

DeleteRow(rowNum) {
    global allData, srnmrSet, lvAll, lvActive, lvScanner, statusBar, port, portDrop
    if rowNum <= 0 || rowNum > allData.Length
        return
    allData.RemoveAt(rowNum)
    srnmrSet := Map()
    for entry in allData
        srnmrSet[entry.srnmr] := true
    RefreshAllViews()
    UpdateBalance()
    if port != ""
        statusBar.Text := "● " allData.Length " checkouts — connected to " portDrop.Text
}

ClearAll(*) {
    global allData, srnmrSet, lvAll, lvActive, lvScanner, statusBar, port, portDrop
    if !allData.Length
        return
    if MsgBox("Clear all " allData.Length " entries from the list?", "Confirm Clear", "YesNo Icon?") = "No"
        return
    allData := []
    srnmrSet := Map()
    RefreshAllViews()
    UpdateBalance()
    if port != ""
        statusBar.Text := "● Connected to " portDrop.Text " — 0 checkouts"
}

UpdateBalance() {
    global allData, balanceLabel
    scanIn := 0
    scanOut := 0
    for entry in allData {
        if entry.scanType = "Scan In"
            scanIn++
        else
            scanOut++
    }
    unmatched := Abs(scanIn - scanOut)
    balanceLabel.Text := "In: " scanIn "  |  Out: " scanOut "  |  " (unmatched > 0 ? unmatched " unmatched" : "Balanced")
}

MatchesSearch(entry) {
    global searchText
    if searchText = ""
        return true
    searchLower := StrLower(searchText)
    return InStr(StrLower(entry.srnmr), searchLower)
        || InStr(StrLower(entry.empID), searchLower)
        || InStr(StrLower(entry.phone), searchLower)
}

GetActiveCheckouts() {
    global allData
    active := []
    scanned := Map()
    for entry in allData {
        if !scanned.Has(entry.srnmr)
            scanned[entry.srnmr] := { in: 0, out: 0 }
        if entry.scanType = "Scan In"
            scanned[entry.srnmr].in++
        else
            scanned[entry.srnmr].out++
    }

    for entry in allData {
        if scanned[entry.srnmr].in > scanned[entry.srnmr].out && entry.scanType = "Scan In"
            active.Push(entry)
    }
    return active
}

RefreshAllViews() {
    global allData, lvAll, lvActive, lvScanner, searchText

    lvAll.Delete()
    lvActive.Delete()
    lvScanner.Delete()

    for entry in allData {
        if MatchesSearch(entry)
            lvAll.Add("", entry.timestamp, entry.srnmr, entry.mdnmr, entry.depot,
                entry.empID, entry.phone, entry.scanType)
    }

    activeCheckouts := GetActiveCheckouts()
    for entry in activeCheckouts {
        if MatchesSearch(entry)
            lvActive.Add("", entry.timestamp, entry.srnmr, entry.mdnmr, entry.depot,
                entry.empID, entry.phone, "")
    }

    PopulateScannerView()
}

PopulateScannerView() {
    global allData, lvScanner, searchText

    lvScanner.Delete()

    scanners := []
    for entry in allData {
        if MatchesSearch(entry) {
            found := false
            for s in scanners {
                if s = entry.srnmr {
                    found := true
                    break
                }
            }
            if !found
                scanners.Push(entry.srnmr)
        }
    }

    scanners := SortArray(scanners)

    for srnmr in scanners {
        for entry in allData {
            if entry.srnmr = srnmr && entry.scanType = "Scan In" && MatchesSearch(entry)
                lvScanner.Add("", entry.timestamp, entry.srnmr, entry.mdnmr, entry.depot,
                    entry.empID, entry.phone, entry.scanType)
        }
        for entry in allData {
            if entry.srnmr = srnmr && entry.scanType = "Scan Out" && MatchesSearch(entry)
                lvScanner.Add("", entry.timestamp, entry.srnmr, entry.mdnmr, entry.depot,
                    entry.empID, entry.phone, entry.scanType)
        }
    }
}

SortArray(arr) {
    sorted := arr
    loop sorted.Length - 1 {
        loop sorted.Length - A_Index {
            if sorted[A_Index] > sorted[A_Index + 1] {
                tmp := sorted[A_Index]
                sorted[A_Index] := sorted[A_Index + 1]
                sorted[A_Index + 1] := tmp
            }
        }
    }
    return sorted
}

; =========================================================================
; Save / load
; =========================================================================

OnClose(*) {
    SaveData()
    ExitApp()
}

SaveData() {
    global allData, DATA_PATH
    try {
        f := FileOpen(DATA_PATH, "w", "UTF-8-RAW")
        f.WriteLine("Timestamp,srnmr,mdnmr,depot,empID,phone,scanType")
        for entry in allData
            f.WriteLine(CsvField(entry.timestamp) "," CsvField(entry.srnmr) "," CsvField(entry.mdnmr) ","
                . CsvField(entry.depot) "," CsvField(entry.empID) "," CsvField(entry.phone) "," CsvField(entry.scanType))
        f.Close()
    }
}

LoadData() {
    global allData, srnmrSet, DATA_PATH
    if !FileExist(DATA_PATH)
        return
    try {
        loop read DATA_PATH {
            if A_Index = 1
                continue
            parts := StrSplit(RTrim(A_LoopReadLine, "`r"), ",")
            if parts.Length < 7
                continue
            entry := { timestamp: parts[1], srnmr: parts[2], mdnmr: parts[3],
                depot: parts[4], empID: parts[5], phone: parts[6], scanType: parts[7] }
            allData.Push(entry)
            srnmrSet[entry.srnmr] := true
        }
        RefreshAllViews()
        UpdateBalance()
    }
}

CsvField(val) {
    val := String(val)
    if InStr(val, ",") || InStr(val, '"') || InStr(val, "`n")
        return '"' StrReplace(val, '"', '""') '"'
    return val
}

; =========================================================================
; Port management
; =========================================================================

AutoConnect() {
    global portDrop, baudDrop, port, portsList, INI_PATH

    savedPort := IniRead(INI_PATH, "Connection", "Port", "")
    savedBaud := IniRead(INI_PATH, "Connection", "Baud", "9600")

    for i, val in ["9600", "19200", "38400", "57600", "115200"]
        if val = savedBaud {
            baudDrop.Value := i
            break
        }

    targetPort := savedPort != "" ? savedPort : (portsList.Length ? portsList[1] : "")
    if targetPort = ""
        return

    for i, p in portsList
        if p = targetPort {
            portDrop.Value := i
            break
        }

    if portDrop.Value = 0
        return

    try {
        port := SerialPort(portDrop.Text, Integer(baudDrop.Text))
        SetConnected(true)
    }
}

RefreshPorts() {
    global portDrop, portsList
    portsList := []
    try loop reg "HKLM\HARDWARE\DEVICEMAP\SERIALCOMM"
        portsList.Push(RegRead())

    loop portsList.Length - 1
        loop portsList.Length - A_Index {
            n1 := Integer(RegExReplace(portsList[A_Index], "\D"))
            n2 := Integer(RegExReplace(portsList[A_Index + 1], "\D"))
            if n1 > n2 {
                tmp := portsList[A_Index]
                portsList[A_Index] := portsList[A_Index + 1]
                portsList[A_Index + 1] := tmp
            }
        }

    portDrop.Delete()
    for p in portsList
        portDrop.Add([p])
    if portsList.Length
        portDrop.Value := 1
}

ToggleConnect(*) {
    global port, portDrop, baudDrop, rxBuffer
    if port != "" {
        port.Close()
        port := ""
        rxBuffer := ""
        SetConnected(false)
        return
    }
    if portDrop.Value = 0 {
        MsgBox "No COM port selected."
        return
    }
    try {
        port := SerialPort(portDrop.Text, Integer(baudDrop.Text))
        IniWrite(portDrop.Text, INI_PATH, "Connection", "Port")
        IniWrite(baudDrop.Text, INI_PATH, "Connection", "Baud")
        SetConnected(true)
    } catch as e {
        MsgBox "Failed to connect:`n" e.Message
    }
}

SetConnected(connected) {
    global connectBtn, statusDot, statusBar, portDrop, baudDrop
    if connected {
        connectBtn.Text := "Disconnect"
        statusDot.Text := "● Connected to " portDrop.Text " at " baudDrop.Text " baud"
        statusDot.SetFont("c008800 s10")
        statusBar.Text := "● Connected to " portDrop.Text " at " baudDrop.Text " baud — 0 checkouts"
        statusBar.SetFont("c008800 s10")
    } else {
        connectBtn.Text := "Connect"
        statusDot.Text := "● Disconnected"
        statusDot.SetFont("cCC0000 s10")
        statusBar.Text := "● Not connected."
        statusBar.SetFont("cCC0000 s10")
    }
}