//
//  HostLookup.cpp
//  XpressNetQt examples: RS-Bus Decoder Scanner
//
//  Created by Aiko Pras on 23-12-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  See HostLookup.h
//

#include "HostLookup.h"
#include <QHostAddress>
#include <QHostInfo>
#include <QThread>
#include <memory>
#ifndef Q_OS_WIN
#include <netdb.h>
#include <sys/socket.h>
#endif

void HostLookup::start(const QString &host, QObject *context, std::function<void(QString address)> ready)
{
  if (!QHostAddress(host).isNull()) {
    ready(host);
    return;
  }
  std::shared_ptr<QString> address = std::make_shared<QString>();
  QThread *thread = QThread::create([host, address]() { *address = ipv4Address(host); });
  QObject::connect(thread, &QThread::finished, context, [address, ready]() { ready(*address); });
  QObject::connect(thread, &QThread::finished, thread, &QObject::deleteLater);
  thread->start();
}

QString HostLookup::ipv4Address(const QString &host)
{
#ifdef Q_OS_WIN
  // Qt has no lookup for IPv4 only: take the first IPv4 address
  const QList<QHostAddress> addresses = QHostInfo::fromName(host).addresses();
  for (const QHostAddress &address : addresses) {
    if (address.protocol() == QAbstractSocket::IPv4Protocol) return address.toString();
  }
  return QString();
#else
  addrinfo hints = {};
  hints.ai_family = AF_INET;                              // IPv4 only
  hints.ai_socktype = SOCK_STREAM;
  addrinfo *result = nullptr;
  if (getaddrinfo(host.toUtf8().constData(), nullptr, &hints, &result) != 0) return QString();
  QString address = QHostAddress(result->ai_addr).toString();
  freeaddrinfo(result);
  return address;
#endif
}
