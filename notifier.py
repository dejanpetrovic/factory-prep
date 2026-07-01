"""
notifier.py  —  Send the STARTED / READY / FINISHED / FAILED emails.
================================================================================
A thin wrapper over Graph.send_mail that applies the recipient lists from config
and the TEST_REDIRECT_EMAIL safety valve. It is deliberately fail-SOFT: if an
email can't be sent, it logs the error but does NOT crash the run (a missed
notification shouldn't stop the files from being produced).
================================================================================
"""
from __future__ import annotations
import logging
import config

log = logging.getLogger("notify")


def send(graph, subject: str, text: str = "", cc=None) -> None:
    """Send one notification email through the given Graph client.
    graph  : the Graph instance app.py already created (reuses its token).
    subject: email subject.
    text   : email body (plain text).
    cc     : override the default Cc list (the FINISHED email passes the wider list).
    """
    to = list(config.MAIL_TO)
    ccx = list(cc if cc is not None else config.MAIL_CC)

    # SAFETY VALVE: if TEST_REDIRECT_EMAIL is set, send everything to that one
    # address instead of the team, and note who it WOULD have gone to in the body.
    if config.TEST_REDIRECT_EMAIL:
        text = f"[TEST MODE] intended To: {to}  CC: {ccx}\n\n{text}"
        to, ccx = [config.TEST_REDIRECT_EMAIL], []

    try:
        graph.send_mail(config.MAIL_SENDER, to, ccx, subject, text)
        log.info("mail sent: %s", subject)
    except Exception:
        # Never let an email failure abort the run — just record it.
        log.exception("mail failed: %s", subject)
