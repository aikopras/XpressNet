//
//  main.cpp
//  XpressNetQt examples: XpressNet Multiple Instances
//
//  Created by Aiko Pras on 05-11-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  Starts the form FrmStart (.NET: the startup form of the project)
//

#include <QApplication>
#include "FrmStart.h"

int main(int argc, char *argv[])
{
  QApplication app(argc, argv);
  QApplication::setApplicationName("XpressNet Multiple Instances");       // The settings are stored under this name
#ifdef Q_OS_MACOS
  QApplication::setStyle("Fusion");                       // The buttons of the macOS style do not fit in the forms
#endif
  FrmStart form;
  form.show();
  return app.exec();
}
