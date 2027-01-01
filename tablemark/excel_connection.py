"""One-time approval of a personal Excel reader, independent of copy actions."""
from AppKit import (
    NSAlert, NSAlertFirstButtonReturn, NSApplication, NSButton, NSFont,
    NSModalPanelRunLoopMode, NSModalResponseOK, NSPopUpButton, NSSavePanel, NSTextView,
    NSWorkspace,
)
from Foundation import NSObject, NSRunLoop, NSURL
import objc

from . import excel_attachment as attachment
from .excel_formula import (
    AUTOMATION_DENIED, CONNECTION_FAILED, EXCEL_NOT_RUNNING, ExcelFormulaError, NSAppleScriptExecutor,
)
from .excel_reader import reader_source
from .i18n import t


class _ScriptChoice(NSObject):
    """Keep Connect disabled until the user has picked a replacement."""

    @objc.IBAction
    def selectReader_(self, sender):
        self.button.setEnabled_(sender.indexOfSelectedItem() > 0)


class _DocumentPreview(NSObject):
    """Let the user inspect the exact text to be saved, without executing it."""

    @objc.IBAction
    def showSource_(self, sender):
        alert = NSAlert.alloc().init()
        alert.setMessageText_(t("connection.source", self.lang))
        alert.setInformativeText_(t("connection.scope", self.lang))
        scroll = NSTextView.scrollableTextView()
        scroll.setFrame_(((0, 0), (580, 320)))
        view = scroll.documentView()
        view.setEditable_(False)
        view.setRichText_(False)
        view.setFont_(NSFont.monospacedSystemFontOfSize_weight_(12, 0))
        view.setTextContainerInset_((8, 8))
        alert.setAccessoryView_(scroll)
        alert.addButtonWithTitle_(t("connection.back", self.lang))
        alert.layout()

        def show_start():
            # Populate after AppKit gives the scroll view focus, or the alert
            # can automatically scroll to the middle of a large document.
            view.setString_(self.source)
            view.layoutManager().ensureLayoutForTextContainer_(view.textContainer())
            view.setSelectedRange_((0, 0))
            view.scrollRangeToVisible_((0, 1))
            view.scrollPoint_((0, 0))

        NSRunLoop.currentRunLoop().performInModes_block_([NSModalPanelRunLoopMode], show_start)
        alert.runModal()


def _activate():
    app = NSApplication.sharedApplication()
    if hasattr(app, "activate"):
        app.activate()
    else:
        app.activateIgnoringOtherApps_(True)


def offer_setup(lang) -> bool | None:
    """Return the user's choice, or None to keep the ordinary export error."""
    if attachment.preference() is not None or not NSAppleScriptExecutor().is_excel_running():
        return None
    dialog = NSAlert.alloc().init()
    dialog.setMessageText_(t("connection.unreachable", lang))
    dialog.setInformativeText_(t("connection.retry_hint", lang))
    dialog.addButtonWithTitle_(t("connection.setup", lang))
    dialog.addButtonWithTitle_(t("connection.cancel", lang)).setKeyEquivalent_("\x1b")
    _activate()
    return dialog.runModal() == NSAlertFirstButtonReturn


def _new_document(lang, folder):
    direct = NSAppleScriptExecutor()
    if not direct.is_excel_running():
        raise ExcelFormulaError(EXCEL_NOT_RUNNING)
    proposed = attachment.proposed_document(folder)
    preview = _DocumentPreview.alloc().init()
    preview.lang = lang
    preview.source = reader_source()
    panel = NSSavePanel.savePanel()
    panel.setTitle_(t("connection.title", lang))
    panel.setMessage_(t("connection.save_message", lang))
    panel.setPrompt_(t("connection.save", lang))
    # The per-app folder ends in ".app" (com.tabledown.app). With the
    # default package handling macOS silently selects its parent instead.
    panel.setTreatsFilePackagesAsDirectories_(True)
    panel.setNameFieldLabel_(t("connection.filename", lang))
    panel.setDirectoryURL_(NSURL.fileURLWithPath_isDirectory_(str(folder), True))
    panel.setNameFieldStringValue_(proposed.name)
    panel.setCanCreateDirectories_(False)
    panel.setCanSelectHiddenExtension_(False)
    panel.setShowsTagField_(False)
    panel.setExtensionHidden_(False)
    button = NSButton.buttonWithTitle_target_action_(t("connection.preview", lang), preview, "showSource:")
    button.sizeToFit()
    panel.setAccessoryView_(button)
    _activate()
    if panel.runModal() != NSModalResponseOK:
        return None
    url = panel.URL()
    if url is None:
        return "connection.not_saved"
    try:
        digest = attachment.save_approved_document(url, proposed, preview.source)
    except ExcelFormulaError:
        return "connection.not_saved"
    # Verify once, only after closing the one-file write grant. Even if the
    # connection fails the document remains the user's to inspect or remove.
    try:
        attachment.connect(proposed.name, digest, direct)
    except ExcelFormulaError as error:
        return "connection.saved_denied" if error.code == AUTOMATION_DENIED else "connection.saved_failed"
    return "connection.connected"


def choose_reader(lang):
    try:
        current = attachment.preference()
        enabled = current is not None
    except ExcelFormulaError:
        # A damaged preference must not prevent going back to direct reads.
        current, enabled = None, True
    folder = None
    scripts = {}
    try:
        folder = attachment.scripts_directory()
        scripts = attachment.choices(folder)
    except (OSError, ExcelFormulaError):
        if not enabled:
            raise ExcelFormulaError(CONNECTION_FAILED) from None
    if not enabled and not scripts:
        return _new_document(lang, folder)
    dialog = NSAlert.alloc().init()
    dialog.setMessageText_(t("connection.title", lang))
    buttons = []
    verified = current is not None and scripts.get(current[0]) == current[1]
    suggested = None
    if not enabled and NSAppleScriptExecutor().is_excel_running():
        suggested = attachment.matching_document(scripts)
    if verified:
        intro = t("connection.current", lang).format(name=current[0])
    elif suggested:
        intro = t("connection.saved", lang)
    else:
        intro = t("connection.changed" if enabled else "connection.direct", lang)
    detail = t("connection.approve" if scripts else "connection.empty", lang)
    dialog.setInformativeText_(intro + "\n\n" + detail)
    # Running the check handler executes code. Never preselect an unknown
    # document, even when it is the only file in the user's scripts folder.
    needs_choice = bool(scripts) and not (verified or suggested)
    if folder and not enabled and not suggested:
        buttons.append("new")
    if scripts:
        picker = NSPopUpButton.alloc().initWithFrame_pullsDown_(((0, 0), (300, 28)), False)
        picker.addItemsWithTitles_(list(scripts))
        if needs_choice:
            picker.insertItemWithTitle_atIndex_(t("connection.choose", lang), 0)
            picker.selectItemAtIndex_(0)
        else:
            picker.selectItemWithTitle_(current[0] if verified else suggested)
        picker.setAccessibilityLabel_(t("connection.picker", lang))
        dialog.setAccessoryView_(picker)
        buttons.append("connect")
    if folder and enabled and not verified:
        buttons.append("new")
    if folder:
        buttons.append("folder")
    if enabled:
        buttons.append("disconnect")
    buttons.append("cancel")
    for label in buttons:
        button = dialog.addButtonWithTitle_(t("connection." + label, lang))
        if label == "connect" and needs_choice:
            choice = _ScriptChoice.alloc().init()
            choice.button = button
            button.setEnabled_(False)
            picker.setTarget_(choice)
            picker.setAction_("selectReader:")
        if label == "cancel":
            button.setKeyEquivalent_("\x1b")
    _activate()
    index = dialog.runModal() - NSAlertFirstButtonReturn
    if not 0 <= index < len(buttons):
        return None
    action = buttons[index]
    if action == "new":
        return _new_document(lang, folder)
    if action == "disconnect":
        attachment.disconnect()
        return "connection.disconnected"
    if action == "folder":
        if not NSWorkspace.sharedWorkspace().openURL_(NSURL.fileURLWithPath_(str(folder))):
            raise ExcelFormulaError(CONNECTION_FAILED)
    if action == "connect":
        if needs_choice and picker.indexOfSelectedItem() < 1:
            return None
        name = str(picker.titleOfSelectedItem())
        attachment.connect(name, scripts[name], NSAppleScriptExecutor())
        return "connection.connected"
    return None
