"""COM availability check  replaces the Microsoft Graph authentication module.

With local Outlook COM automation no network token or Azure AD registration is
needed.  This module retains the same public interface (``get_access_token``)
so the rest of the application stays unchanged.
"""
from __future__ import annotations

import logging

log = logging.getLogger(__name__)


def get_access_token(*args, **kwargs) -> None:
    """Verify that the local Outlook COM interface is reachable.

    With COM automation no Bearer token is required.  This function performs a
    lightweight sanity-check (dispatches the Outlook Application object) and
    returns ``None``.  All calendar functions in ``graph.py`` accept
    ``token=None`` and ignore it.

    Raises:
        RuntimeError: if Microsoft Outlook is not installed or not running.
    """
    try:
        import win32com.client  # noqa: PLC0415
        outlook = win32com.client.Dispatch("Outlook.Application")
        outlook.GetNamespace("MAPI")
        log.info("Outlook COM interface is accessible.")
    except Exception as exc:
        raise RuntimeError(
            "Could not connect to local Outlook via COM. "
            "Ensure Microsoft Outlook is installed and running. "
            f"Detail: {exc}"
        ) from exc
    return None
