//
//  AppNap.mm
//  XpressNetQt examples: RS-Bus Decoder Scanner
//
//  Created by Aiko Pras on 23-12-2026.
//  Copyright (c) 2026 by Aiko Pras. All rights reserved.
//
//  See AppNap.h. Objective-C++, macOS only (compiled without ARC, thus with retain and release)
//

#include "AppNap.h"
#import <Foundation/Foundation.h>

static id activity = nil;

void AppNap::prevent()
{
  if (activity != nil) return;
  activity = [[[NSProcessInfo processInfo] beginActivityWithOptions:NSActivityUserInitiated reason:@"Scanning decoders"] retain];
}

void AppNap::allow()
{
  if (activity == nil) return;
  [[NSProcessInfo processInfo] endActivity:activity];
  [activity release];
  activity = nil;
}
