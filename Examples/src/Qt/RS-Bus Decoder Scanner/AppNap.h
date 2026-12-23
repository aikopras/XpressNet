//
//  AppNap.h
//  XpressNetQt examples: RS-Bus Decoder Scanner
//
//  Created by Aiko Pras on 23-12-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  macOS slows down the timers of a program whose window is not visible (App Nap). During a scan this is prevented,
//  since every step of the scan uses a timer. Windows and Linux: nothing needs to be done.
//

#ifndef APPNAP_H
#define APPNAP_H

#include <QtGlobal>

class AppNap
{
public:
#ifdef Q_OS_MACOS
  static void prevent();                                  // At the start of the scan
  static void allow();                                    // At the end of the scan
#else
  static void prevent() {}
  static void allow() {}
#endif
};

#endif // APPNAP_H
