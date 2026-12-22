//
//  LogSettings.h
//  XpressNetQt examples
//
//  Created by Aiko Pras on 22-12-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  The settings for the logfile of the library: what is logged (the attributes LogErrors, LogWarnings,
//  LogHexMessages and LogDetails of XpressNetClass) and the directory of the logfile (empty: the default directory of
//  the library). The connection messages are always logged by the library.
//  This file is the same in every example. To use it:
//  - after new XpressNetClass: LogSettings::apply(XpressNet)
//  - to change the settings:   LogSettings::edit(this, XpressNet) shows a window with the settings, or add a
//    LogSettings object to the preferences window of the program, and call its save()
//  The settings are stored with QSettings, under the name of the program (setApplicationName, see main.cpp).
//  The keys have the same names as the attributes of the library.
//

#ifndef LOGSETTINGS_H
#define LOGSETTINGS_H

#include <QGroupBox>
#include <QCheckBox>
#include <QLineEdit>
#include <QLabel>

class XpressNetClass;

class LogSettings : public QGroupBox
{
  Q_OBJECT

public:
  explicit LogSettings(QWidget *parent = nullptr);
  void save();

  static void apply(XpressNetClass *XpressNet);
  static void edit(QWidget *parent, XpressNetClass *XpressNet);

private:
  QCheckBox *logErrors;
  QCheckBox *logWarnings;
  QCheckBox *logHexMessages;
  QCheckBox *logDetails;
  QLineEdit *logDirectory;
  QLabel *logFileName;

  void chooseDirectory();
  void showFileName();
  static QString fileNameFor(const QString &directory);
};

#endif // LOGSETTINGS_H
