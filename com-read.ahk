#Requires AutoHotkey v2.0+
#Include SerialPort.ahk

port := SerialPort("COM4", 9600)

SetTimer(ReadPort, 100)

ReadPort() {
    if port.BytesAvailable > 0 {
        data := port.Read()
        OutputDebug data
    }
}