//
//  HostLookup.h
//  XpressNetQt examples: RS-Bus Decoder Scanner
//
//  Created by Aiko Pras on 23-12-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  Converts the name of a command station (for example YD7010.local, Bonjour) into its IPv4 address.
//  Without this class the lookup is done by QTcpSocket, which asks for the IPv4 and the IPv6 address. On macOS this
//  may take 5 seconds if a .local device has no IPv6 address, and after 5 seconds the library stops the connection
//  attempt. Therefore only the IPv4 address is requested here (as ping does), before the library is called.
//

#ifndef HOSTLOOKUP_H
#define HOSTLOOKUP_H

#include <QObject>
#include <QString>
#include <functional>

class HostLookup
{
public:
  // ready is called in the thread of context, with the IPv4 address (empty = not found). It is not called if context
  // has been deleted in the meantime. An IP address needs no lookup: ready is then called immediately
  static void start(const QString &host, QObject *context, std::function<void(QString address)> ready);

private:
  static QString ipv4Address(const QString &host);        // Waits for the answer; called in a separate thread
};

#endif // HOSTLOOKUP_H
