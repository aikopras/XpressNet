//
//  PreferencesDialog.cpp
//  XpressNetQt examples: RS-Bus Decoder Scanner
//
//  Created by Aiko Pras on 23-11-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  See PreferencesDialog.h
//

#include "PreferencesDialog.h"
#include "LogSettings.h"
#include "Settings.h"
#include <QCheckBox>
#include <QDialogButtonBox>
#include <QGridLayout>
#include <QHBoxLayout>
#include <QLabel>
#include <QLineEdit>
#include <QPushButton>
#include <QTabWidget>
#include <QVBoxLayout>

// A small grey note below a field
static QLabel *note(const QString &text)
{
  QLabel *label = new QLabel(text);
  label->setWordWrap(true);
  QFont font = label->font();
  font.setPointSizeF(font.pointSizeF() * 0.9);
  label->setFont(font);
  label->setStyleSheet("color: gray;");
  return label;
}

PreferencesDialog::PreferencesDialog(QWidget *parent) : QDialog(parent)
{
  setWindowTitle("RS-Bus Decoder Scanner - Preferences");
  setMinimumWidth(560);
  QVBoxLayout *layout = new QVBoxLayout(this);
  QTabWidget *tabs = new QTabWidget;
  tabs->addTab(stationsTab(), "Command stations");
  tabs->addTab(cvsTab(), "CVs");
  tabs->addTab(liftTab(), "Lift decoder");
  tabs->addTab(logfileTab(), "Logfile");
  layout->addWidget(tabs);
  // OK and Cancel, for all tabs
  layout->addWidget(note("The new values are used the next time SCAN is pushed."));
  QDialogButtonBox *buttons = new QDialogButtonBox(QDialogButtonBox::Ok | QDialogButtonBox::Cancel);
  connect(buttons, &QDialogButtonBox::accepted, this, &PreferencesDialog::save);
  connect(buttons, &QDialogButtonBox::rejected, this, &QDialog::reject);
  layout->addWidget(buttons);
}

// The command stations: the IP address, the decoders to which PoM messages are sent, and the RS-Bus
QWidget *PreferencesDialog::stationsTab()
{
  static const char *pomNames[NUMBER_OF_POM_TYPES] = {"Accessory", "GBM", "IO24"};
  static const char *pomToolTips[NUMBER_OF_POM_TYPES] = {
    "Switch, servo, relays and lift decoders. PoM address: 6999 + RS-Bus address",
    "Track occupancy decoders. PoM address: 6000 + RS-Bus address",
    "TMC 24 Channel IO decoders. PoM address: 5000 + first RS-Bus address" };
  QSettings &s = Settings::settings();
  QWidget *tab = new QWidget;
  QVBoxLayout *layout = new QVBoxLayout(tab);
  QGridLayout *grid = new QGridLayout;
  grid->setHorizontalSpacing(12);
  grid->addWidget(new QLabel("IP address or name"), 0, 1);
  grid->addWidget(new QLabel("Send PoM to"), 0, 2, 1, NUMBER_OF_POM_TYPES);
  grid->addWidget(new QLabel("Listen to"), 0, 2 + NUMBER_OF_POM_TYPES);
  for (int number = 1; number <= MAX_STATIONS; number++) {
    grid->addWidget(new QLabel(QString("Command station %1:").arg(number)), number, 0);
    QLineEdit *field = new QLineEdit(s.value(Settings::ipKey(number)).toString());
    grid->addWidget(field, number, 1);
    ipFields.append(field);
    for (int type = 0; type < NUMBER_OF_POM_TYPES; type++) {
      QCheckBox *box = new QCheckBox(pomNames[type]);
      box->setToolTip(pomToolTips[type]);
      box->setChecked(s.value(Settings::pomKey((pomType_t)type, number)).toBool());
      grid->addWidget(box, number, 2 + type);
      pomBoxes[type].append(box);
    }
    QCheckBox *box = new QCheckBox("RS-Bus");
    box->setToolTip("Feedback, and the answers to PoM messages via RS-Bus address 128");
    box->setChecked(s.value(Settings::rsBusKey(number)).toBool());
    grid->addWidget(box, number, 2 + NUMBER_OF_POM_TYPES);
    rsBusBoxes.append(box);
  }
  grid->setColumnStretch(1, 1);
  layout->addLayout(grid);
  layout->addWidget(note("For example 192.168.0.200 (factory default) or YD7010.local. Empty: not used."));
  layout->addWidget(note("Send PoM to: the decoders that are connected to this command station. "
                         "Listen to: uncheck if no RS-Bus is connected to this command station."));
  layout->addStretch();
  return tab;
}

// The CVs in the table: the common CVs in three columns, then the other CVs
QWidget *PreferencesDialog::cvsTab()
{
  QSettings &s = Settings::settings();
  QWidget *tab = new QWidget;
  QVBoxLayout *layout = new QVBoxLayout(tab);
  layout->addWidget(new QLabel("CVs in the table:"));
  QGridLayout *cvLayout = new QGridLayout;
  int rows = (numberOfCommonCvs + 2) / 3;
  for (int i = 0; i < numberOfCommonCvs; i++) {
    QString title = QString("CV%1 %2%3").arg(commonCvs[i].cv).arg(commonCvs[i].name).arg(commonCvs[i].newOnly ? " *" : "");
    QCheckBox *box = new QCheckBox(title);
    box->setChecked(s.value(Settings::checkedKey(commonCvs[i].cv), false).toBool());
    cvLayout->addWidget(box, i % rows, i / rows);
    cvBoxes.append(box);
  }
  layout->addLayout(cvLayout);
  layout->addWidget(note("* Version 20 or higher only"));
  QHBoxLayout *otherLayout = new QHBoxLayout;
  cvOther = new QLineEdit(s.value("cvOther").toString());
  cvOther->setPlaceholderText("For example: 33, 34, 64");
  QPushButton *overview = new QPushButton("CV overview...");
  overview->setAutoDefault(false);                        // The Return key is for OK
  connect(overview, &QPushButton::clicked, this, &PreferencesDialog::cvOverviewRequested);
  otherLayout->addWidget(new QLabel("Other CVs:"));
  otherLayout->addWidget(cvOther);
  otherLayout->addWidget(overview);
  layout->addLayout(otherLayout);
  layout->addWidget(note("In the table the columns can be moved and resized."));
  layout->addStretch();
  return tab;
}

QWidget *PreferencesDialog::liftTab()
{
  QSettings &s = Settings::settings();
  QWidget *tab = new QWidget;
  QVBoxLayout *layout = new QVBoxLayout(tab);
  liftEnabled = new QCheckBox("Include lift decoder");
  liftEnabled->setChecked(s.value("liftEnabled", false).toBool());
  layout->addWidget(liftEnabled);
  QGridLayout *grid = new QGridLayout;
  liftSwitchAddress = new QLineEdit(s.value("liftSwitchAddress").toString());
  liftSwitchAddress->setMaximumWidth(80);
  liftIrRsAddress = new QLineEdit(s.value("liftIrRsAddress").toString());
  liftIrRsAddress->setMaximumWidth(80);
  grid->addWidget(new QLabel("First switch address:"), 0, 0);
  grid->addWidget(liftSwitchAddress, 0, 1);
  grid->addWidget(new QLabel("RS-Bus address of the IR sensors:"), 1, 0);
  grid->addWidget(liftIrRsAddress, 1, 1);
  grid->setColumnStretch(2, 1);
  layout->addLayout(grid);
  layout->addWidget(note("The PoM address of the lift decoder is (switch address - 1) / 4 + 7000. "
                         "The command stations with Accessory checked are used."));
  layout->addWidget(note("The IR sensors use this RS-Bus address and the next one. Empty: no IR sensors."));
  layout->addStretch();
  return tab;
}

// What the library logs, and the directory of the logfile
QWidget *PreferencesDialog::logfileTab()
{
  QWidget *tab = new QWidget;
  QVBoxLayout *layout = new QVBoxLayout(tab);
  logSettings = new LogSettings;
  layout->addWidget(logSettings);
  layout->addStretch();
  return tab;
}

void PreferencesDialog::save()
{
  QSettings &s = Settings::settings();
  for (int i = 0; i < ipFields.count(); i++) s.setValue(Settings::ipKey(i + 1), ipFields[i]->text().trimmed());
  for (int type = 0; type < NUMBER_OF_POM_TYPES; type++) {
    for (int i = 0; i < pomBoxes[type].count(); i++) s.setValue(Settings::pomKey((pomType_t)type, i + 1), pomBoxes[type][i]->isChecked());
  }
  for (int i = 0; i < rsBusBoxes.count(); i++) s.setValue(Settings::rsBusKey(i + 1), rsBusBoxes[i]->isChecked());
  for (int i = 0; i < cvBoxes.count(); i++) s.setValue(Settings::checkedKey(commonCvs[i].cv), cvBoxes[i]->isChecked());
  s.setValue("cvOther", cvOther->text());
  s.setValue("liftEnabled", liftEnabled->isChecked());
  s.setValue("liftSwitchAddress", liftSwitchAddress->text().trimmed());
  s.setValue("liftIrRsAddress", liftIrRsAddress->text().trimmed());
  logSettings->save();
  accept();
}
