#!/usr/bin/env python3
"""Normalize legacy binary PowerPoint document properties through UNO.

This helper is intentionally run with the system/LibreOffice Python that ships
the ``uno`` module.  The main service remains stdlib-only and invokes this
script in a bounded subprocess.
"""

from __future__ import annotations

import contextlib
import json
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from datetime import UTC, datetime
from pathlib import Path

import uno
from com.sun.star.beans import PropertyValue
from common import subprocess_creationflags


def _property(name: str, value: object) -> PropertyValue:
    item = PropertyValue()
    item.Name = name
    item.Value = value
    return item


def _parse_datetime(value: str):
    candidate = value.strip()
    if candidate.endswith("Z"):
        candidate = candidate[:-1] + "+00:00"
    parsed = datetime.fromisoformat(candidate)
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=UTC)
    parsed = parsed.astimezone(UTC)
    result = uno.createUnoStruct("com.sun.star.util.DateTime")
    result.Year = parsed.year
    result.Month = parsed.month
    result.Day = parsed.day
    result.Hours = parsed.hour
    result.Minutes = parsed.minute
    result.Seconds = parsed.second
    result.NanoSeconds = parsed.microsecond * 1000
    result.IsUTC = True
    return result


def _datetime_key(value) -> tuple[int, ...] | None:
    if not getattr(value, "Year", 0):
        return None
    return (
        value.Year,
        value.Month,
        value.Day,
        value.Hours,
        value.Minutes,
        value.Seconds,
        value.NanoSeconds,
    )


def _connect(pipe_name: str):
    local_context = uno.getComponentContext()
    resolver = local_context.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_context
    )
    address = f"uno:pipe,name={pipe_name};urp;StarOffice.ComponentContext"
    last_error = None
    for _ in range(100):
        try:
            return resolver.resolve(address)
        except Exception as exc:  # UNO raises implementation-specific exceptions
            last_error = exc
            time.sleep(0.05)
    raise RuntimeError(f"could not connect to LibreOffice: {last_error}")


def main() -> int:
    if len(sys.argv) != 5:
        print("usage: ppt_legacy_uno.py SOFFICE INPUT OUTPUT PROFILE_JSON", file=sys.stderr)
        return 2
    soffice, input_name, output_name, profile_json = sys.argv[1:]
    options = json.loads(profile_json)
    input_path = Path(input_name).resolve()
    output_path = Path(output_name).resolve()
    pipe_name = f"watermarks_{uuid.uuid4().hex}"

    with tempfile.TemporaryDirectory(prefix="watermarks-ppt-") as temp_dir:
        profile_path = Path(temp_dir, "profile")
        process = subprocess.Popen(
            [
                soffice,
                f"-env:UserInstallation={uno.systemPathToFileUrl(str(profile_path))}",
                "--headless",
                "--nologo",
                "--nodefault",
                "--nofirststartwizard",
                "--norestore",
                f"--accept=pipe,name={pipe_name};urp;StarOffice.ServiceManager",
            ],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
            text=True,
            creationflags=subprocess_creationflags,
        )
        document = None
        try:
            context = _connect(pipe_name)
            desktop = context.ServiceManager.createInstanceWithContext(
                "com.sun.star.frame.Desktop", context
            )
            document = desktop.loadComponentFromURL(
                uno.systemPathToFileUrl(str(input_path)),
                "_blank",
                0,
                (_property("Hidden", True), _property("ReadOnly", False)),
            )
            if document is None:
                raise RuntimeError("LibreOffice could not load the PPT")
            properties = document.getDocumentProperties()

            if options.get("title") is not None:
                properties.Title = options["title"]
            properties.Author = options.get("creator", "")
            properties.ModifiedBy = options.get("last_modified_by", "")
            # LibreOffice increments EditingCycles while saving, so subtract
            # one to serialize the requested random delta exactly.
            try:
                revision_base = max(int(properties.EditingCycles), 0)
            except (TypeError, ValueError):
                revision_base = 0
            revision_delta = max(1, min(int(options.get("revision_increment", 1)), 100))
            properties.EditingCycles = max(revision_base + revision_delta - 1, 0)

            if options.get("created"):
                properties.CreationDate = _parse_datetime(options["created"])
            created_key = _datetime_key(properties.CreationDate)
            if options.get("modified"):
                modification = _parse_datetime(options["modified"])
            elif options.get("use_clean_time_as_modified", True):
                modification = _parse_datetime(datetime.now(UTC).isoformat())
            else:
                modification = properties.ModificationDate
            if created_key is not None:
                modified_key = _datetime_key(modification)
                if modified_key is None or modified_key < created_key:
                    modification = properties.CreationDate
            properties.ModificationDate = modification

            staging = Path(temp_dir, "normalized.ppt")
            document.storeAsURL(
                uno.systemPathToFileUrl(str(staging)),
                (
                    _property("FilterName", "MS PowerPoint 97"),
                    _property("Overwrite", True),
                ),
            )
            document.close(True)
            document = None
            output_path.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(staging, output_path)
        finally:
            if document is not None:
                with contextlib.suppress(Exception):
                    document.close(True)
            process.terminate()
            try:
                _stdout, stderr = process.communicate(timeout=5)
            except subprocess.TimeoutExpired:
                process.kill()
                _stdout, stderr = process.communicate()
            if process.returncode not in (0, -15) and not output_path.exists():
                raise RuntimeError(stderr.strip() or "LibreOffice failed")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
