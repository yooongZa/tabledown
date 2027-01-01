"""Nonactivating feedback for explicit Excel copies, on the app thread."""

from AppKit import (
    NSColor, NSEvent, NSFloatingWindowLevel, NSFont, NSImage, NSImageView, NSPanel, NSProgressIndicator,
    NSFontWeightMedium, NSImageSymbolConfiguration, NSProgressIndicatorSpinningStyle,
    NSScreen, NSTextField, NSVisualEffectView,
    NSVisualEffectMaterialPopover, NSVisualEffectStateActive,
    NSWindowCollectionBehaviorCanJoinAllSpaces, NSWindowCollectionBehaviorFullScreenAuxiliary,
    NSWindowStyleMaskNonactivatingPanel,
)
from Foundation import NSMakeRect, NSPointInRect, NSRunLoop, NSRunLoopCommonModes, NSTimer
from time import monotonic

from .clipboard import clipboard_change_count
from .i18n import SUPPORTED_LANGUAGES, t
from .logger import log


class CopyProgress:
    """One panel for the whole copy. Never make it key or activate the app."""

    def __init__(self):
        self.panel = self.timer = self.phase = self.generation = None

    def hide_ready(self):
        if self.phase == "copy_ready":
            self.hide()

    def hide(self):
        timer, active = self.timer, self.phase
        self.timer = self.phase = self.generation = None
        try:
            if timer is not None:
                timer.invalidate()
            if active is not None and self.panel is not None:
                self.panel.orderOut_(None)
                self.spinner.stopAnimation_(None)
        except Exception as exc:
            log(f"copy indicator cleanup failed: {type(exc).__name__}")
            self.panel = self.spinner = self.check = self.headline = self.detail = None

    def prepare(self, language):
        """Lay out static labels once. Do not order the panel in or contact Excel."""
        if self.panel is None:
            try:
                self._create(language)
            except Exception as exc:
                log(f"copy indicator setup failed: {type(exc).__name__}")

    def _expire(self, timer):
        if timer is not self.timer:
            return
        try:
            if monotonic() < self.deadline and clipboard_change_count() == self.generation:
                return
        except Exception:
            pass
        self.hide()

    def localize(self, language):
        if self.panel is None or self.phase is None:
            return
        message = t(self.phase + ".title", language)
        self.headline.setStringValue_(message)
        self.detail.setStringValue_(t(self.phase + ".detail", language))
        self.spinner.setAccessibilityLabel_(message)
        self.check.setAccessibilityLabel_(t("copy_ready.title", language))

    def show(self, phase, language, *, generation=None):
        try:
            if self.timer is not None:
                self.hide()
            opening = self.phase is None
            self.phase = phase
            done = phase == "copy_ready"
            if done and (generation is None or generation != clipboard_change_count()):
                self.hide()
                return
            if self.panel is None:
                self._create(language)
            if opening:
                # The user may have moved the pointer to another display.
                screen = next((s for s in NSScreen.screens() if NSPointInRect(NSEvent.mouseLocation(), s.frame())),
                              NSScreen.mainScreen())
                if screen is None:
                    self.hide()
                    return
                bounds, size = screen.visibleFrame(), self.panel.frame().size
                self.panel.setFrameOrigin_((bounds.origin.x + (bounds.size.width - size.width) / 2,
                                            bounds.origin.y + bounds.size.height - size.height - 18))
            self.localize(language)
            self.check.setHidden_(not done)
            self.spinner.setHidden_(done)
            if done:
                self.spinner.stopAnimation_(None)
                # Only while this manual confirmation is visible. Never read
                # clipboard contents or start the automatic conversion watcher.
                self.generation = generation
                self.deadline = monotonic() + 1.4
                self.timer = NSTimer.timerWithTimeInterval_repeats_block_(0.1, True, self._expire)
                if self.timer is None:
                    self.hide()
                    return
                NSRunLoop.mainRunLoop().addTimer_forMode_(self.timer, NSRunLoopCommonModes)
            else:
                self.spinner.startAnimation_(None)
            if opening:
                self.panel.orderFrontRegardless()
        except Exception as exc:
            self.hide()
            log(f"copy indicator unavailable: {type(exc).__name__}")

    def _create(self, language):
        headline = NSTextField.labelWithString_("")
        headline.setFont_(NSFont.boldSystemFontOfSize_(14))
        detail = NSTextField.labelWithString_("")
        detail.setFont_(NSFont.systemFontOfSize_(12))
        detail.setTextColor_(NSColor.secondaryLabelColor())

        # Size once for every phase and language, including mid-copy changes.
        width = 284
        for code in SUPPORTED_LANGUAGES:
            for phase in ("copy_pending", "markdown_pending", "xml_pending", "analysis", "copy_ready"):
                for label, key in ((headline, ".title"), (detail, ".detail")):
                    label.setStringValue_(t(phase + key, code))
                    label.sizeToFit()
                    width = max(width, 86 + label.frame().size.width)
        for label in (headline, detail):
            label.setFrameSize_((width - 82, label.frame().size.height))
        height = 82
        panel = NSPanel.alloc().initWithContentRect_styleMask_backing_defer_(
            NSMakeRect(0, 0, width, height), NSWindowStyleMaskNonactivatingPanel, 2, False,
        )
        panel.setReleasedWhenClosed_(False)
        panel.setHidesOnDeactivate_(False)
        panel.setIgnoresMouseEvents_(True)
        panel.setLevel_(NSFloatingWindowLevel)
        panel.setCollectionBehavior_(NSWindowCollectionBehaviorCanJoinAllSpaces |
                                     NSWindowCollectionBehaviorFullScreenAuxiliary)
        panel.setOpaque_(False)
        panel.setBackgroundColor_(NSColor.clearColor())
        panel.setHasShadow_(True)
        content = NSVisualEffectView.alloc().initWithFrame_(NSMakeRect(0, 0, width, height))
        content.setMaterial_(NSVisualEffectMaterialPopover)
        content.setState_(NSVisualEffectStateActive)
        content.setWantsLayer_(True)
        content.layer().setCornerRadius_(15)
        content.layer().setMasksToBounds_(True)
        panel.setContentView_(content)
        spinner = NSProgressIndicator.alloc().initWithFrame_(NSMakeRect(18, 25, 32, 32))
        spinner.setStyle_(NSProgressIndicatorSpinningStyle)
        spinner.setIndeterminate_(True)
        check = NSImageView.alloc().initWithFrame_(NSMakeRect(18, 25, 32, 32))
        check.setImage_(NSImage.imageWithSystemSymbolName_accessibilityDescription_(
            "checkmark.circle.fill", t("copy_ready.title", language),
        ))
        check.setContentTintColor_(NSColor.systemGreenColor())
        check.setSymbolConfiguration_(NSImageSymbolConfiguration.configurationWithPointSize_weight_(
            23, NSFontWeightMedium,
        ))
        headline.setFrameOrigin_((64, 44))
        detail.setFrameOrigin_((64, 22))
        for view in (spinner, check, headline, detail):
            content.addSubview_(view)
        self.panel, self.spinner, self.check = panel, spinner, check
        self.headline, self.detail = headline, detail
