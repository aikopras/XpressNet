# Examples (Qt: macOS)
The Qt examples can also be built for macOS, from the same source code as for Windows and Linux (see [Examples-Windows.md](Examples-Windows.md) and [Examples-Linux.md](Examples-Linux.md)). They exist next to the Xcode examples in Objective-C ([src/macOS](../macOS/Examples.md)), which use the macOS version of the library.

The compiled programs are in [Examples/compiled/macOS-Qt](../../compiled/macOS-Qt), one zip file per example, with the Qt frameworks. They run on macOS 14.4 or later (Apple silicon and Intel); for older macOS versions, use the [Xcode examples](../../compiled/macOS). The programs are not notarized by Apple, so macOS blocks them the first time they are opened. To allow it, open System Settings → Privacy & Security and click "Open Anyway". Allow the access to the local network when macOS asks for it; otherwise the connections to the command station fail.

The names are the same as those of the Xcode examples. To keep both versions on one Mac, put them in different folders. Their settings are stored separately.

## Building ##
Needed: Xcode (start it once after installing), and Qt 6 with the components macOS, Additional Libraries → Qt Serial Port, and Build Tools → CMake, installed in the default folder `~/Qt`. Unzip (or clone) the complete repository and keep its directory structure. In Terminal, in the directory `Examples/src/Qt`:

    ./build-macos.sh

(or `sh build-macos.sh`, if the file is not executable after unzipping). The script removes the directories `build` and `deploy`, builds the library and all six examples (Release, universal binary), adds the Qt frameworks, and makes `Examples/compiled/macOS-Qt/<example>.zip`. The programs themselves are also in `deploy`. For another Qt version, change the two settings at the top of the file. The icon and the properties of the application bundle (`Info.plist.in`) are in the directory `resources` of every example.

## Differences with the .NET examples ##
- The USB port (and the serial port) is the name of the serial device, for example `/dev/cu.usbserial-A1B2C3`. The list contains the serial ports that Qt finds; another name can be typed.
- The logfiles are written to `~/Library/Logs/TMC-Logfiles`. What is logged (errors, warnings, a hex dump and a description of the messages; default: everything) and the directory can be set with the button "Logfile..." (RS-Bus Decoder Scanner: in the preferences), and are kept for the next start (LogSettings.cpp, the same in every example). In XpressNet Multiple Instances a change applies to its own form, and to the forms that are opened later.
- The LEDs are a small widget (Led.h / Led.cpp, in every example). A Led can also be created in the code, for example for a grid of many LEDs.
- The font sizes of the forms are adapted to macOS (FontSizes.h), and the programs always use the light appearance.

## XpressNet Basic Test ##
The basic use of the library: connecting via TCP/IP or USB, requesting version information, switching accessories (with automatic deactivation), requesting switch and RS-Bus feedback, and controlling locomotives and their functions (F0 to F68). It also shows how the application can set what is logged, and the directory for the logfiles. Messages of the library (SendError, interface nicht / wieder adressiert) are shown in the status line.

## XpressNet Test ##
With this test program a large number of XpressNet commands can be tested (also serial connections, model time, programming and the erweiterte Versionsinformation), and the responses of the command station can be viewed.

## Z21 Basic Test ##
With this test program a limited number of Z21 commands can be tested, and the responses of the command station can be viewed. After "Set" the library sets the broadcast flags of the Z21; this makes the status LEDs (NotAus, NotHalt, Programmier Mode) and the turnout info work.

## XpressNet Multiple Instances ##
An application can create multiple XpressNet objects. Every click on "Add XpressNet" or "Add Z21" opens a new form (XpressNet Test or Z21 Basic Test) with its own XpressNet object. In the logfile every XpressNet object has its own letter (A, B, …). Closing the start form closes the other forms as well.

## RS-Bus Monitor ##
Shows the feedback information of all 128 RS-Bus addresses: 4 blocks of 32 rows, each row with 8 LEDs (two nibbles of 4 bits) and a small square for the type of the last feedback message (blue: feedback decoder, green: switch decoder with feedback, red: information from the command station). "Get RS-Bus data" requests both nibbles of all 128 addresses, in two parts of 128 requests (the FIFO of the library holds 128 messages); the second part is requested as soon as the answer on the last request of the first part has been received. The program also converts an RS-Bus address into switch addresses, and vice versa. The matrix is drawn by PanelManager (PanelManager.cpp, as in VB6 and .NET). The IP address is kept for the next start, in `~/Library/Preferences/com.rs-bus-monitor.Settings.plist` (QSettings).

## RS-Bus Decoder Scanner ##
Qt version of the Xcode example: finds the decoders with RS-Bus feedback on up to 5 command stations (Lenz LAN/USB interfaces), and reads via PoM their type, software version and other CVs, which can be chosen in the preferences (in the program menu). The results are shown in a table, that can be saved as CSV file. The lift decoder, whose PoM address does not follow from its RS-Bus address, can be included via the preferences. For each command station can be set to which decoders PoM messages are sent (Accessory, GBM and/or IO24, each with its own range of PoM addresses), and whether we listen to the RS-Bus of that command station (version 1.2). Instead of an IP address a name can be entered, such as `YD7010.local`. This example shows how multiple XpressNet objects (one per command station) are used: the signals of every XpressNet object are connected to lambda functions that add the command station (DecoderScanner.cpp). The CV overview (Help → CV overview…) is the same HTML file as in the Xcode version. The settings are kept with QSettings, in `~/Library/Preferences/com.rs-bus-decoder-scanner.Settings.plist`.
