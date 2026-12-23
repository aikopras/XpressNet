# Voorbeelden (Qt: macOS)
De Qt voorbeelden kunnen ook voor macOS gebouwd worden, uit dezelfde source code als voor Windows en Linux (zie [Voorbeelden-Windows.md](Voorbeelden-Windows.md) en [Voorbeelden-Linux.md](Voorbeelden-Linux.md)). Ze bestaan naast de Xcode voorbeelden in Objective-C ([src/macOS](../macOS/Voorbeelden.md)), die de macOS versie van de library gebruiken.

De gecompileerde programma's staan in [Examples/compiled/macOS-Qt](../../compiled/macOS-Qt), één zip file per voorbeeld, met de Qt frameworks. Ze draaien op macOS 14.4 of nieuwer (Apple silicon en Intel); gebruik voor oudere macOS versies de [Xcode voorbeelden](../../compiled/macOS). De programma's zijn niet door Apple genotariseerd; macOS blokkeert ze daarom de eerste keer dat ze geopend worden. Om het toe te staan: open Systeeminstellingen → Privacy en beveiliging en klik op "Toch openen". Sta toegang tot het lokale netwerk toe als macOS daarom vraagt, anders mislukken de verbindingen met de centrale.

De namen zijn dezelfde als die van de Xcode voorbeelden. Zet ze in verschillende mappen om beide versies op één Mac te bewaren. De instellingen worden apart bewaard.

## Bouwen ##
Nodig: Xcode (na het installeren één keer starten) en Qt 6 met de onderdelen macOS, Additional Libraries → Qt Serial Port en Build Tools → CMake, geïnstalleerd in de standaardmap `~/Qt`. Pak de complete repository uit (of clone die) en laat de directory structuur intact. In Terminal, in de directory `Examples/src/Qt`:

    ./build-macos.sh

(of `sh build-macos.sh`, als de file na het uitpakken niet uitvoerbaar is). Het script verwijdert de directories `build` en `deploy`, bouwt de library en alle zes voorbeelden (Release, universal binary), voegt de Qt frameworks toe, en maakt `Examples/compiled/macOS-Qt/<voorbeeld>.zip`. De programma's zelf staan ook in `deploy`. Pas voor een andere Qt versie de twee instellingen bovenin het bestand aan. Het icoon en de eigenschappen van het programma (`Info.plist.in`) staan in de directory `resources` van ieder voorbeeld.

## Verschillen met de .NET voorbeelden ##
- De USB poort (en de seriële poort) is de naam van het seriële device, bijvoorbeeld `/dev/cu.usbserial-A1B2C3`. De lijst bevat de seriële poorten die Qt vindt; een andere naam kan ingetypt worden.
- De logfiles worden geschreven in `~/Library/Logs/TMC-Logfiles`. Wat er gelogd wordt (fouten, waarschuwingen, een hex dump en een beschrijving van de berichten; standaard: alles) en de directory zijn in te stellen met de knop "Logfile..." (RS-Bus Decoder Scanner: in de preferences), en worden bewaard voor de volgende start (LogSettings.cpp, in ieder voorbeeld gelijk). Bij XpressNet Multiple Instances geldt een wijziging voor het eigen form, en voor de forms die daarna geopend worden.
- De lampjes zijn een kleine widget (Led.h / Led.cpp, in ieder voorbeeld). Een Led kan ook in de code gemaakt worden, bijvoorbeeld voor een raster met veel lampjes.
- De lettergroottes van de forms zijn aangepast aan macOS (FontSizes.h), en de programma's gebruiken altijd de lichte weergave.

## XpressNet Basic Test ##
Het basis gebruik van de library: verbinden via TCP/IP of USB, versie informatie opvragen, wissels schakelen (met automatische deactivering), wissel- en RS-Bus terugmeldingen opvragen, en locomotieven en hun functies (F0 t/m F68) besturen. Daarnaast laat het zien hoe de applicatie kan instellen wat er gelogd wordt, en de directory voor de logfiles. Meldingen van de library (SendError, interface nicht / wieder adressiert) staan in de statusregel.

## XpressNet Test ##
Met dit test programma kunnen een groot aantal XpressNet commando's worden getest (ook seriële verbindingen, modeltijd, programmeren en de erweiterte Versionsinformation), en bekeken worden welke responses door de centrale worden verstuurd.

## Z21 Basic Test ##
Met dit test programma kunnen een beperkt aantal Z21 commando's worden getest, en bekeken worden welke responses door de centrale worden verstuurd. Na "Set" zet de library de broadcast flags van de Z21; daardoor werken de status lampjes (NotAus, NotHalt, Programmier Mode) en de wisselmeldingen.

## XpressNet Multiple Instances ##
Het is mogelijk om meerdere XpressNet objecten te maken binnen één applicatie. Iedere klik op "Add XpressNet" of "Add Z21" opent een nieuw form (XpressNet Test of Z21 Basic Test) met een eigen XpressNet object. In de logfile heeft ieder XpressNet object een eigen letter (A, B, …). Het sluiten van het start form sluit ook de andere forms.

## RS-Bus Monitor ##
Toont de terugmeld informatie van alle 128 RS-Bus adressen: 4 blokken van 32 rijen, iedere rij met 8 lampjes (twee nibbles van 4 bits) en een klein vierkantje voor het type van de laatste terugmelding (blauw: terugmeld decoder, groen: wissel decoder met terugmelding, rood: informatie van de centrale). "Get RS-Bus data" vraagt beide nibbles van alle 128 adressen op, in twee delen van 128 verzoeken (de FIFO van de library bevat 128 berichten); het tweede deel wordt opgevraagd zodra het antwoord op het laatste verzoek van het eerste deel ontvangen is. Daarnaast rekent het programma een RS-Bus adres om naar wissel adressen, en omgekeerd. De matrix wordt getekend door PanelManager (PanelManager.cpp, zoals bij VB6 en .NET). Het IP adres wordt bewaard voor de volgende start, in `~/Library/Preferences/com.rs-bus-monitor.Settings.plist` (QSettings).

## RS-Bus Decoder Scanner ##
Qt versie van het Xcode voorbeeld: zoekt de decoders met RS-Bus terugmelding op maximaal 5 centrales (Lenz LAN/USB interfaces), en leest via PoM hun type, software versie en andere CVs, die in de preferences gekozen kunnen worden (in het programma menu). De resultaten staan in een tabel, die als CSV file bewaard kan worden. De lift decoder, waarvan het PoM adres niet uit het RS-Bus adres volgt, kan via de preferences meegenomen worden. Per centrale kan aangegeven worden naar welke decoders PoM opdrachten gestuurd worden (Accessory, GBM en/of IO24, ieder met een eigen reeks PoM adressen), en of er naar de RS-Bus van die centrale geluisterd wordt (versie 1.2). In plaats van een IP adres kan ook een naam ingevuld worden, zoals `YD7010.local`. Dit voorbeeld laat zien hoe meerdere XpressNet objecten (één per centrale) gebruikt worden: de signals van ieder XpressNet object zijn verbonden met lambda functies die de centrale toevoegen (DecoderScanner.cpp). Het CV overzicht (Help → CV overview…) is dezelfde HTML file als in de Xcode versie. De instellingen worden met QSettings bewaard, in `~/Library/Preferences/com.rs-bus-decoder-scanner.Settings.plist`.
