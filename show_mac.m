/*
	A Cocoa program that shows any text piped to it in a read-only text view so that it can be easily reviewed with a screen reader.
	This is the macOS counterpart of show.c.

	Copyright (c) 2026 Carter Temm, under the MIT license (see the file license).
*/

#import <Cocoa/Cocoa.h>
#include <sys/stat.h>

enum { STATUS_HEIGHT = 22, READ_CHUNK = 65536 };

static NSString* text;
static unichar* chars;
static NSTextField* status;
static NSRunningApplication* previous_app;

static NSString* lossy_utf8(NSData* data) {
	const unsigned char* b = data.bytes;
	NSMutableString* s = [NSMutableString string];
	NSUInteger n = data.length, run = 0, i = 0;
	while(i < n) {
		NSUInteger len = b[i] < 0x80 ? 1 : b[i] < 0xE0 ? 2 : b[i] < 0xF0 ? 3 : 4;
		if(len == 1 || (i + len <= n && [[NSString alloc] initWithBytes:b + i length:len encoding:NSUTF8StringEncoding])) {
			i += len;
			continue;
		}
		[s appendFormat:@"%@\uFFFD", [[NSString alloc] initWithBytes:b + run length:i - run encoding:NSUTF8StringEncoding]];
		run = ++i;
	}
	[s appendString:[[NSString alloc] initWithBytes:b + run length:n - run encoding:NSUTF8StringEncoding]];
	return s;
}

static NSString* decode(NSData* data, BOOL is_file) {
	const unsigned char* b = data.bytes;
	NSUInteger n = data.length, odd_zeros = 0;
	NSString* s = nil;
	if(n >= 2 && ((b[0] == 0xFF && b[1] == 0xFE) || (b[0] == 0xFE && b[1] == 0xFF)))
		s = [[NSString alloc] initWithData:data encoding:NSUTF16StringEncoding];
	for(NSUInteger i = 1; i < n; i += 2) odd_zeros += !b[i];
	if(!s && is_file && n % 2 == 0 && odd_zeros * 4 >= n)
		s = [[NSString alloc] initWithData:data encoding:NSUTF16LittleEndianStringEncoding];
	NSStringEncoding file_encodings[] = {NSUTF8StringEncoding, NSWindowsCP1252StringEncoding, NSISOLatin1StringEncoding};
	for(int i = 0; !s && is_file && i < 3; i++)
		s = [[NSString alloc] initWithData:data encoding:file_encodings[i]];
	if(!s) s = lossy_utf8(data);
	return s.length && [s characterAtIndex:0] == 0xFEFF ? [s substringFromIndex:1] : s;
}

static void update_status(NSTextView* tv) {
	NSUInteger caret = tv.selectedRange.location, line = 1;
	for(NSUInteger i = 0; i < caret; i++) line += chars[i] == '\n';
	status.stringValue = [NSString stringWithFormat:@"line %lu, character %lu, %lu%%", line, caret, caret * 100 / text.length];
}

@interface App : NSObject <NSApplicationDelegate, NSTextViewDelegate>
@end

@implementation App
- (void)applicationDidFinishLaunching:(NSNotification*)n {
	[NSApp activate];
}
- (BOOL)applicationShouldTerminateAfterLastWindowClosed:(NSApplication*)app {
	return YES;
}
- (void)applicationWillTerminate:(NSNotification*)n {
	[NSApp yieldActivationToApplication:previous_app];
	[previous_app activateWithOptions:0];
}
- (void)textViewDidChangeSelection:(NSNotification*)n {
	update_status(n.object);
}
- (BOOL)textView:(NSTextView*)tv doCommandBySelector:(SEL)sel {
	if(sel != @selector(cancelOperation:)) return NO;
	[tv.window performClose:nil];
	return YES;
}
- (void)saveDocumentAs:(id)sender {
	NSSavePanel* panel = [NSSavePanel savePanel];
	NSError* error;
	panel.nameFieldStringValue = @"output.txt";
	if([panel runModal] == NSModalResponseOK && ![text writeToURL:panel.URL atomically:YES encoding:NSUTF8StringEncoding error:&error])
		[[NSAlert alertWithError:error] runModal];
}
@end

static void build_menu(void) {
	NSString* f3 = [NSString stringWithFormat:@"%C", (unichar)NSF3FunctionKey];
	NSEventModifierFlags cmd = NSEventModifierFlagCommand, shift = NSEventModifierFlagShift;
	SEL find = @selector(performTextFinderAction:);
	struct { int menu; NSString* title; SEL action; NSString* key; NSEventModifierFlags mods; NSInteger tag; } items[] = {
		{0, @"Quit show", @selector(terminate:), @"q", cmd, 0},
		{1, @"Save As…", @selector(saveDocumentAs:), @"s", cmd, 0},
		{1, @"Close", @selector(performClose:), @"w", cmd, 0},
		{2, @"Copy", @selector(copy:), @"c", cmd, 0},
		{2, @"Select All", @selector(selectAll:), @"a", cmd, 0},
		{2, @"Find…", find, @"f", cmd, NSTextFinderActionShowFindInterface},
		{2, @"Find Next", find, @"g", cmd, NSTextFinderActionNextMatch},
		{2, @"Find Previous", find, @"g", cmd | shift, NSTextFinderActionPreviousMatch},
		{2, @"Use Selection for Find", find, @"e", cmd, NSTextFinderActionSetSearchString},
		{2, @"Find Next", find, f3, 0, NSTextFinderActionNextMatch},
		{2, @"Find Previous", find, f3, shift, NSTextFinderActionPreviousMatch},
	};
	NSString* titles[] = {@"show", @"File", @"Edit"};
	NSMenu* menus[3];
	NSApp.mainMenu = [NSMenu new];
	for(int i = 0; i < 3; i++)
		[NSApp.mainMenu addItemWithTitle:titles[i] action:nil keyEquivalent:@""].submenu = menus[i] = [[NSMenu alloc] initWithTitle:titles[i]];
	for(size_t i = 0; i < sizeof(items) / sizeof(items[0]); i++) {
		NSMenuItem* item = [menus[items[i].menu] addItemWithTitle:items[i].title action:items[i].action keyEquivalent:items[i].key];
		item.keyEquivalentModifierMask = items[i].mods;
		item.tag = items[i].tag;
		item.hidden = item.allowsKeyEquivalentWhenHidden = items[i].key == f3;
	}
}

int main(void) {
	NSMutableData* data = [NSMutableData data];
	char buffer[READ_CHUNK];
	ssize_t got;
	struct stat st;
	if(isatty(STDIN_FILENO)) {
		puts("This tool displays any text piped to it in a multi-line text box for screen reader accessibility. You should either run \"command | show\" or \"show < filename\".");
		return 0;
	}
	while((got = read(STDIN_FILENO, buffer, sizeof(buffer))) > 0) [data appendBytes:buffer length:got];
	fstat(STDIN_FILENO, &st);
	text = decode(data, S_ISREG(st.st_mode));
	if(!text.length) return 0;
	chars = malloc(text.length * sizeof(unichar));
	[text getCharacters:chars range:NSMakeRange(0, text.length)];
	previous_app = NSWorkspace.sharedWorkspace.frontmostApplication;
	[NSApplication sharedApplication];
	NSApp.activationPolicy = NSApplicationActivationPolicyRegular;
	App* app = [App new];
	NSApp.delegate = app;
	build_menu();
	NSWindow* window = [[NSWindow alloc] initWithContentRect:NSScreen.mainScreen.visibleFrame styleMask:NSWindowStyleMaskTitled | NSWindowStyleMaskClosable | NSWindowStyleMaskResizable | NSWindowStyleMaskMiniaturizable backing:NSBackingStoreBuffered defer:NO];
	NSRect r = window.contentView.bounds;
	NSScrollView* scroll = [NSTextView scrollableTextView];
	NSTextView* tv = scroll.documentView;
	window.title = @"output";
	window.releasedWhenClosed = NO;
	scroll.frame = NSMakeRect(0, STATUS_HEIGHT, r.size.width, r.size.height - STATUS_HEIGHT);
	scroll.autoresizingMask = NSViewWidthSizable | NSViewHeightSizable;
	scroll.hasHorizontalScroller = YES;
	tv.editable = NO;
	tv.usesFindBar = YES;
	tv.incrementalSearchingEnabled = YES;
	tv.horizontallyResizable = YES;
	tv.maxSize = NSMakeSize(CGFLOAT_MAX, CGFLOAT_MAX);
	tv.textContainer.widthTracksTextView = NO;
	tv.textContainer.containerSize = NSMakeSize(CGFLOAT_MAX, CGFLOAT_MAX);
	tv.string = text;
	tv.font = [NSFont monospacedSystemFontOfSize:0 weight:NSFontWeightRegular];
	tv.selectedRange = NSMakeRange(0, 0);
	tv.delegate = app;
	status = [NSTextField labelWithString:@""];
	status.frame = NSMakeRect(4, 0, r.size.width - 8, STATUS_HEIGHT);
	status.autoresizingMask = NSViewWidthSizable;
	[window.contentView addSubview:scroll];
	[window.contentView addSubview:status];
	update_status(tv);
	[window makeKeyAndOrderFront:nil];
	[window makeFirstResponder:tv];
	[NSApp run];
	return 0;
}
