//
//  FontSizes.h
//  XpressNetQt examples
//
//  Created by Aiko Pras on 22-12-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  The font sizes in the .ui files are for Windows and Linux, where 1 point is 1.33 pixels (96 dpi).
//  On macOS 1 point is 1 pixel (72 dpi), and all texts would be too small. Therefore on macOS all font sizes are
//  multiplied by 96 / 72, so that the texts have the same size in pixels as on Windows and Linux.
//

#ifndef FONTSIZES_H
#define FONTSIZES_H

#include <QFont>
#include <QWidget>

#ifdef Q_OS_MACOS
constexpr double FONT_SCALE = 96.0 / 72.0;
#else
constexpr double FONT_SCALE = 1.0;
#endif

// Scales the font sizes of a form. To be called once, after setupUi. The .ui file must have a font size for the form
// itself: the widgets without a font of their own use that size
inline void scaleFontSizes(QWidget *form)
{
  if (FONT_SCALE == 1.0) return;
  // First collect all sizes, since changing the font of a widget also changes the widgets inside it
  QList<QWidget *> widgets = form->findChildren<QWidget *>();
  widgets.prepend(form);
  QList<double> sizes;
  for (QWidget *widget : widgets) sizes.append(widget->font().pointSizeF());
  for (int i = 0; i < widgets.size(); i++) {
    QFont font = widgets[i]->font();
    font.setPointSizeF(sizes[i] * FONT_SCALE);
    widgets[i]->setFont(font);
  }
}

#endif // FONTSIZES_H
