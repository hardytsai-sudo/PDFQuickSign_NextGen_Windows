These Connect.cs and Probe.cs sources were recovered from the user's previous
PDFQuickSign attachments. They are included to keep the current Outlook code
unchanged. No Outlook COM registration occurs during BUILD_EXE.bat.

The existing PDFQuickSign.snk private strong-name key was NOT in the uploaded
files; it has deliberately NOT been regenerated. The previously installed and
working Outlook add-in remains registered and will continue to use its existing
DLL/identity if the user keeps that installed add-in and launches the new EXE.

To support the Add-in's 'Enable/Repair' action on another workstation, copy the
ORIGINAL stable PDFQuickSign.snk (from the existing trusted project) to this
folder BEFORE building, after verifying that it is the right key. Never add an
untrusted or newly generated key just to make the status appear successful.

These are strong-name keys, not Windows publisher Authenticode code signing keys.
