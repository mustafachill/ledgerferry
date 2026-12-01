# Security

LedgerFerry handles a company's complete financial data. Please report a vulnerability privately through GitHub's
**Report a vulnerability** button (Security tab of this repository) rather than in a public issue.

Never attach a company file, an extract folder, `manifest.json` or anything containing company data to a report.
Element names, status codes, counts and the LedgerFerry/QuickBooks versions are enough.

Design guarantees you can rely on and report against:

- Only qbXML query requests from a fixed allow-list are sent to QuickBooks; anything else is refused before it is
  sent (`qbxml.send`).
- Nothing is sent over the network by LedgerFerry. Data stays in the output folder you choose.
- The output folder is new or empty and is made readable by the current Windows user only; a folder that already
  holds other files, or that the user does not own, is refused.
- The default output folder is `%USERPROFILE%\LedgerFerry`, outside OneDrive's default backup folders; Check and
  the window warn when the chosen folder is inside OneDrive.
- On a QuickBooks crash, automatic recovery acts only on dialogs owned by QuickBooks' own `QBW.EXE` (checked by full
  path) or on Windows' own terminate box for `QBW.EXE`. That box is recognized by its title and its owner only (the
  crashed program's path is not checked): the title is `QBW.EXE - …`, optionally preceded by the crashed window's
  title and `: `, with no other `<program>.EXE - ` part, and the owner is the csrss.exe of the user's own Windows
  session, identified by its process id without opening it. It clicks **Don't Send** (never *Send*) in QuickBooks'
  crash dialog and the single OK button of the terminate box and of QuickBooks' "Information" message, and ends that
  crashed `QBW.EXE` process. A click is reported only when the window is gone afterwards; a click that did not close
  it is not repeated, and LedgerFerry asks you to click OK (it only closes the message). Windows shows these
  terminate boxes one at a time: a box raised while another is on screen waits in a queue and appears only once that
  one is closed. So after Don't Send on a recognized crash LedgerFerry first answers a terminate box an earlier
  crash left on screen, then this crash's own, and at the end of a run in which QuickBooks' crash dialog was
  recognized it answers the terminate boxes still on screen one after another as Windows shows them (at most 30,
  each under the same title, owner and single-button rules), or asks you to click OK on the one that remains.
  `--no-auto-recover` turns every click and the ending of `QBW.EXE` off; LedgerFerry still reads the titles of
  windows on screen to notice the crash dialog and a leftover terminate box (it never prints or stores them) and
  only prints a line asking you to click OK.
