//
//  LogSettings.cpp
//  XpressNetQt examples
//
//  Created by Aiko Pras on 22-12-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  See LogSettings.h
//

#include "LogSettings.h"
#include "XpressNet.h"
#include "XpressNetLogFile.h"
#include <QCoreApplication>
#include <QDialog>
#include <QDialogButtonBox>
#include <QDir>
#include <QFileDialog>
#include <QFileInfo>
#include <QHBoxLayout>
#include <QPushButton>
#include <QSettings>
#include <QVBoxLayout>

LogSettings::LogSettings(QWidget *parent) : QGroupBox("Logfile", parent)
{
  // Everything is logged by default
  QSettings settings(QCoreApplication::applicationName(), "Settings");
  logErrors = new QCheckBox("Errors");
  logErrors->setChecked(settings.value("LogErrors", true).toBool());
  logErrors->setToolTip("Errors: indicate a hardware or software problem");
  logWarnings = new QCheckBox("Warnings");
  logWarnings->setChecked(settings.value("LogWarnings", true).toBool());
  logWarnings->setToolTip("Warnings: may indicate a software problem");
  logHexMessages = new QCheckBox("Hex messages");
  logHexMessages->setChecked(settings.value("LogHexMessages", true).toBool());
  logHexMessages->setToolTip("Hex dump of the transmitted and received messages");
  logDetails = new QCheckBox("Details");
  logDetails->setChecked(settings.value("LogDetails", true).toBool());
  logDetails->setToolTip("Description of the transmitted and received messages");
  QHBoxLayout *boxes = new QHBoxLayout;
  for (QCheckBox *box : {logErrors, logWarnings, logHexMessages, logDetails}) boxes->addWidget(box);
  boxes->addStretch();
  // The directory. The buttons should not react on Return in one of the fields
  logDirectory = new QLineEdit(QDir::toNativeSeparators(settings.value("LogDirectory").toString()));
  logDirectory->setPlaceholderText("Default directory of the library");
  logDirectory->setMinimumWidth(300);
  QPushButton *buttonChoose = new QPushButton("Choose...");
  buttonChoose->setAutoDefault(false);
  QPushButton *buttonDefault = new QPushButton("Default");
  buttonDefault->setAutoDefault(false);
  QHBoxLayout *directory = new QHBoxLayout;
  directory->addWidget(new QLabel("Directory:"));
  directory->addWidget(logDirectory);
  directory->addWidget(buttonChoose);
  directory->addWidget(buttonDefault);
  // The name of the logfile, which can be copied
  logFileName = new QLabel;
  logFileName->setTextInteractionFlags(Qt::TextSelectableByMouse);
  QVBoxLayout *layout = new QVBoxLayout(this);
  layout->addLayout(boxes);
  layout->addLayout(directory);
  layout->addWidget(logFileName);
  showFileName();
  connect(logDirectory, &QLineEdit::editingFinished, this, &LogSettings::showFileName);
  connect(buttonChoose, &QPushButton::clicked, this, &LogSettings::chooseDirectory);
  connect(buttonDefault, &QPushButton::clicked, this, [this]() { logDirectory->clear(); showFileName(); });
}

void LogSettings::save()
{
  QSettings settings(QCoreApplication::applicationName(), "Settings");
  settings.setValue("LogErrors", logErrors->isChecked());
  settings.setValue("LogWarnings", logWarnings->isChecked());
  settings.setValue("LogHexMessages", logHexMessages->isChecked());
  settings.setValue("LogDetails", logDetails->isChecked());
  settings.setValue("LogDirectory", QDir::fromNativeSeparators(logDirectory->text().trimmed()));
}

void LogSettings::apply(XpressNetClass *XpressNet)
{
  QSettings settings(QCoreApplication::applicationName(), "Settings");
  XpressNet->LogErrors = settings.value("LogErrors", true).toBool();
  XpressNet->LogWarnings = settings.value("LogWarnings", true).toBool();
  XpressNet->LogHexMessages = settings.value("LogHexMessages", true).toBool();
  XpressNet->LogDetails = settings.value("LogDetails", true).toBool();
  // The constructor of XpressNetClass opened the logfile in the default directory. For another directory this must be
  // repeated: OpenLogfile rotates the logfiles if needed, and writes an empty line
  QString fileName = fileNameFor(settings.value("LogDirectory").toString());
  if (fileName != XpressNet->Logfile->logFileName) {
    XpressNet->Logfile->setLogDirectory(QFileInfo(fileName).absolutePath());
    XpressNet->Logfile->OpenLogfile();
  }
}

void LogSettings::edit(QWidget *parent, XpressNetClass *XpressNet)
{
  QDialog dialog(parent);
  dialog.setWindowTitle("Logfile");
  LogSettings *logSettings = new LogSettings;
  QDialogButtonBox *buttons = new QDialogButtonBox(QDialogButtonBox::Ok | QDialogButtonBox::Cancel);
  connect(buttons, &QDialogButtonBox::accepted, &dialog, &QDialog::accept);
  connect(buttons, &QDialogButtonBox::rejected, &dialog, &QDialog::reject);
  QVBoxLayout *layout = new QVBoxLayout(&dialog);
  layout->addWidget(logSettings);
  layout->addWidget(buttons);
  if (dialog.exec() != QDialog::Accepted) return;
  logSettings->save();
  apply(XpressNet);
}

void LogSettings::chooseDirectory()
{
  // The dialog starts in the directory of the current logfile
  QString start = QFileInfo(fileNameFor(logDirectory->text())).absolutePath();
  QString directory = QFileDialog::getExistingDirectory(this, "Directory for the logfile", start);
  if (directory.isEmpty()) return;                        // Cancel
  logDirectory->setText(QDir::toNativeSeparators(directory));
  showFileName();
}

void LogSettings::showFileName()
{
  logFileName->setText("Logfile: " + QDir::toNativeSeparators(fileNameFor(logDirectory->text())));
}

QString LogSettings::fileNameFor(const QString &directory)
{
  // The library determines the name of the logfile. A new LogFileClass object has the default directory, which is kept
  // if directory is empty or can not be created. The XpressNet object is not used for this, so nullptr is allowed
  LogFileClass logFile(nullptr);
  logFile.setLogDirectory(QDir::fromNativeSeparators(directory.trimmed()));
  return logFile.logFileName;
}
