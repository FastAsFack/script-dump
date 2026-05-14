#Requires AutoHotkey v2.0+
#Include SerialPort.ahk

port := ""
rxBuffer := ""
allData := []
srnmrInfo := Map()  ; srnmr -> {count, firstSeen, lastSeen, dupRow}

g := Gui(, "Serial Duplicate Checker")
g.OnEvent("Close", (*) => ExitApp())
g.SetFont("s10", "Segoe UI")

; --- connection group ---
g.Add("GroupBox", "x8 y5 w964 h48", "Connection")

g.Add("Text", "x20 y23 w35", "Port:")
portDrop := g.Add("DropDownList", "x58 y21 w105")

g.Add("Text", "x175 y23 w38", "Baud:")
baudDrop := g.Add("DropDownList", "x216 y21 w95", ["9600", "19200", "38400", "57600", "115200"])
baudDrop.Value := 1

connectBtn := g.Add("Button", "x322 y19 w95 h26", "Connect")
connectBtn.OnEvent("Click", ToggleConnect)

g.Add("Button", "x424 y19 w80 h26", "Refresh").OnEvent("Click", (*) => RefreshPorts())

statusDot := g.Add("Text", "x516 y23 w135 h20", "● Disconnected")
statusDot.SetFont("cCC0000 s10")

; --- filter + action row ---
dupCheck := g.Add("Checkbox", "x12 y62 w178 h24", "Show duplicates only")
dupCheck.OnEvent("Click", (*) => RebuildList())

countLabel := g.Add("Text", "x198 y63 w255 h22", "")

g.Add("Button", "x468 y59 w90 h26", "Export Excel").OnEvent("Click", ExportExcel)
g.Add("Button", "x564 y59 w90 h26", "Clear").OnEvent("Click", ClearData)

; --- main listview ---
lv := g.Add("ListView", "x10 y92 w575 h365 +LV0x10020", ["Timestamp", "srnmr", "mdnmr", "depot"])
lv.ModifyCol(1, 165)
lv.ModifyCol(2, 155)
lv.ModifyCol(3, 90)
lv.ModifyCol(4, 80)

; --- vertical separator ---
g.Add("Text", "x593 y92 w2 h365 0x10")

; --- duplicates summary panel ---
g.Add("Text", "x603 y92 w375 h20", "Duplicate Summary")

lvDup := g.Add("ListView", "x603 y112 w375 h345 +LV0x10020", ["srnmr", "Count", "First Seen", "Last Seen"])
lvDup.ModifyCol(1, 115)
lvDup.ModifyCol(2, 55)
lvDup.ModifyCol(3, 95)
lvDup.ModifyCol(4, 95)

; --- status bar ---
g.Add("Text", "x0 y463 w990 h2 0x10")
statusBar := g.Add("Text", "x10 y468 w960 h20", "Not connected.")

g.Show("w988 h494")
RefreshPorts()
SetTimer(ReadPort, 100)

; --- serial reading ---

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
                ParseAndAdd(Trim(line))
        }
    }
}

ParseAndAdd(line) {
    global allData, srnmrInfo, lv, lvDup, dupCheck

    if !RegExMatch(line, "^\[(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})\] srnmr: (\w+)\\nmdnmr: (\w+)\\ndepot: (\d+)", &m)
        return

    timestamp := m[1]
    srnmr := m[2]
    mdnmr := m[3]
    depot := m[4]
    time := SubStr(timestamp, 12)  ; HH:MM:SS only

    if srnmrInfo.Has(srnmr) {
        info := srnmrInfo[srnmr]
        info.count++
        info.lastSeen := timestamp
        count := info.count
    } else {
        srnmrInfo[srnmr] := { count: 1, firstSeen: timestamp, lastSeen: timestamp, dupRow: 0 }
        count := 1
    }

    allData.Push({ timestamp: timestamp, srnmr: srnmr, mdnmr: mdnmr, depot: depot })

    UpdateStatus()

    showDupsOnly := dupCheck.Value

    ; Avoid adding a row that RebuildList() would immediately delete
    if count = 2 && showDupsOnly {
        RebuildList()
    } else if !showDupsOnly || count > 1 {
        lv.Add("", timestamp, srnmr, mdnmr, depot, count)
        lv.Modify(lv.GetCount(), "Vis")
    }

    ; Update the count column on all existing main lv rows for this srnmr
    if count > 1 {
        loop lv.GetCount() {
            if lv.GetText(A_Index, 2) = srnmr
                lv.Modify(A_Index, "", , , , , count)
        }
    }

    ; Update the duplicates summary panel
    if count = 2 {
        row := lvDup.Add("", srnmr, count, SubStr(srnmrInfo[srnmr].firstSeen, 12), time)
        srnmrInfo[srnmr].dupRow := row
    } else if count > 2 {
        dupRow := srnmrInfo[srnmr].dupRow
        if dupRow > 0
            lvDup.Modify(dupRow, "", , count, , time)
    }
}

; --- list management ---

RebuildList() {
    global lv, allData, srnmrInfo, dupCheck
    showDupsOnly := dupCheck.Value
    lv.Delete()
    for entry in allData {
        count := srnmrInfo[entry.srnmr].count
        if showDupsOnly && count = 1
            continue
        lv.Add("", entry.timestamp, entry.srnmr, entry.mdnmr, entry.depot, count)
    }
    UpdateStatus()
}

ClearData(*) {
    global allData, srnmrInfo, rxBuffer, lv, lvDup
    allData := []
    srnmrInfo := Map()
    rxBuffer := ""
    lv.Delete()
    lvDup.Delete()
    UpdateStatus()
}

ExportExcel(*) {
    global allData, srnmrInfo
    if !allData.Length {
        MsgBox "No data to export."
        return
    }
    path := FileSelect("S16", "export.xlsx", "Save as Excel", "Excel Files (*.xlsx)")
    if path = ""
        return
    if !RegExMatch(path, "i)\.xlsx$")
        path .= ".xlsx"

    ; RGB(r,g,b) as Excel long: r + g*256 + b*65536
    headerColor := 68 + (114 * 256) + (196 * 65536)   ; steel blue
    dupColor := 255 + (204 * 256) + (204 * 65536)    ; light red
    white := 255 + (255 * 256) + (255 * 65536)

    try {
        xl := ComObject("Excel.Application")
        xl.Visible := false
        xl.DisplayAlerts := false
        wb := xl.Workbooks.Add()

        ; --- Sheet 1: All Data ---
        ws1 := wb.Worksheets(1)
        ws1.Name := "All Data"

        for i, h in ["Timestamp", "srnmr", "mdnmr", "depot", "Count"] {
            ws1.Cells(1, i).Value := h
            ws1.Cells(1, i).Font.Bold := true
            ws1.Cells(1, i).Interior.Color := headerColor
            ws1.Cells(1, i).Font.Color := white
        }

        row := 2
        for entry in allData {
            count := srnmrInfo[entry.srnmr].count
            ws1.Cells(row, 1).Value := entry.timestamp
            ws1.Cells(row, 2).Value := entry.srnmr
            ws1.Cells(row, 3).Value := entry.mdnmr
            ws1.Cells(row, 4).Value := entry.depot
            ws1.Cells(row, 5).Value := count
            if count > 1
                ws1.Cells(row, 1).EntireRow.Interior.Color := dupColor
            row++
        }
        ws1.Columns("A:E").AutoFit()

        ; --- Sheet 2: Duplicates Summary ---
        ws2 := wb.Worksheets.Add(, wb.Worksheets(wb.Worksheets.Count))
        ws2.Name := "Duplicates"

        for i, h in ["srnmr", "Count", "First Seen", "Last Seen"] {
            ws2.Cells(1, i).Value := h
            ws2.Cells(1, i).Font.Bold := true
            ws2.Cells(1, i).Interior.Color := headerColor
            ws2.Cells(1, i).Font.Color := white
        }

        row := 2
        for srnmr, info in srnmrInfo {
            if info.count < 2
                continue
            ws2.Cells(row, 1).Value := srnmr
            ws2.Cells(row, 2).Value := info.count
            ws2.Cells(row, 3).Value := info.firstSeen
            ws2.Cells(row, 4).Value := info.lastSeen
            row++
        }
        ws2.Columns("A:D").AutoFit()

        wb.Worksheets(1).Activate()
        wb.SaveAs(path, 51)   ; 51 = xlOpenXMLWorkbook (.xlsx)
        wb.Close(false)
        xl.Quit()

        MsgBox "Exported " allData.Length " rows to:`n" path
    } catch as e {
        try xl.Quit()
        MsgBox "Export failed:`n" e.Message "`n`nMake sure Microsoft Excel is installed."
    }
}

; --- status helpers ---

UpdateStatus() {
    global allData, srnmrInfo, countLabel, statusBar, port, portDrop, baudDrop
    dupes := 0
    for _, info in srnmrInfo
        if info.count > 1
            dupes++
    countLabel.Text := "Total: " allData.Length "  |  Duplicate srnmr values: " dupes
    if port != ""
        statusBar.Text := "Connected to " portDrop.Text " at " baudDrop.Text " baud  —  " allData.Length " entries received"
}

SetConnected(connected) {
    global connectBtn, statusDot, statusBar, portDrop, baudDrop
    if connected {
        connectBtn.Text := "Disconnect"
        statusDot.Text := "● Connected"
        statusDot.SetFont("c008800 s10")
        statusBar.Text := "Connected to " portDrop.Text " at " baudDrop.Text " baud"
    } else {
        connectBtn.Text := "Connect"
        statusDot.Text := "● Disconnected"
        statusDot.SetFont("cCC0000 s10")
        statusBar.Text := "Not connected."
    }
}

; --- port management ---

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
        SetConnected(true)
    } catch as e {
        MsgBox "Failed to connect:`n" e.Message
    }
}