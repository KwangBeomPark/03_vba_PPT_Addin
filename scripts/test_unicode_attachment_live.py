"""Verify Korean PowerPoint attachment names in the signing-source VBA and CDO MIME output."""

import argparse
import base64
import re
import shutil
import sys
import tempfile
from email import policy
from email.parser import Parser
from pathlib import Path

import win32com.client


sys.stdout.reconfigure(encoding="utf-8")
sys.stderr.reconfigure(encoding="utf-8")

KOREAN_FILE_NAME = "분기 실적 보고서 2026.pptm"


def unfold_headers(raw_message):
    return re.sub(r"\r?\n[ \t]+", " ", raw_message)


def vba_percent_encode_utf8(value):
    encoded = []
    for byte_value in value.encode("utf-8"):
        if (
            ord("0") <= byte_value <= ord("9")
            or ord("A") <= byte_value <= ord("Z")
            or ord("a") <= byte_value <= ord("z")
            or byte_value in (ord("-"), ord("."), ord("_"))
        ):
            encoded.append(chr(byte_value))
        else:
            encoded.append(f"%{byte_value:02X}")
    return "".join(encoded)


def attachment_header_excerpt(raw_message):
    lines = raw_message.splitlines()
    selected = []
    include_continuation = False
    for line in lines:
        is_target = line.lower().startswith(("content-type:", "content-disposition:"))
        if is_target or (include_continuation and line.startswith((" ", "\t"))):
            selected.append(line)
        include_continuation = is_target or (
            include_continuation and line.startswith((" ", "\t"))
        )
        if include_continuation and line == "":
            include_continuation = False
    return "\n".join(selected)


def main(source_pptm):
    source_path = Path(source_pptm).resolve()
    if not source_path.is_file():
        raise FileNotFoundError(source_path)

    powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
    powerpoint.Visible = True
    macro_source = None

    try:
        macro_source = powerpoint.Presentations.Open(
            str(source_path), ReadOnly=True, Untitled=False, WithWindow=False
        )
        macro_prefix = f"{source_path.name}!"
        disposition = powerpoint.Run(
            macro_prefix + "Mail_BuildAttachmentContentDisposition", KOREAN_FILE_NAME
        )
        content_type = powerpoint.Run(
            macro_prefix + "Mail_BuildAttachmentContentType", KOREAN_FILE_NAME
        )

        expected_percent = vba_percent_encode_utf8(KOREAN_FILE_NAME)
        expected_word = "=?utf-8?B?" + base64.b64encode(
            KOREAN_FILE_NAME.encode("utf-8")
        ).decode("ascii") + "?="
        cdo_input_word = "=?us-ascii?B?" + base64.b64encode(
            expected_word.encode("ascii")
        ).decode("ascii") + "?="

        assert f'filename="{cdo_input_word}"' in disposition
        assert "filename*=UTF-8''" + expected_percent in disposition
        assert f'name="{cdo_input_word}"' in content_type
        assert "name*=UTF-8''" + expected_percent in content_type
        assert content_type.startswith(
            "application/vnd.ms-powerpoint.presentation.macroEnabled.12;"
        )

        with tempfile.TemporaryDirectory(prefix="pltools_attachment_") as temp_dir:
            attachment_path = Path(temp_dir) / KOREAN_FILE_NAME
            shutil.copy2(source_path, attachment_path)

            message = win32com.client.Dispatch("CDO.Message")
            message.From = "sender@example.com"
            message.To = "recipient@example.com"
            message.Subject = "Unicode attachment test"
            message.HTMLBody = "<p>test</p>"
            powerpoint.Run(
                macro_prefix + "Mail_AddUnicodeSafeAttachment",
                message,
                str(attachment_path),
            )

            stream = message.GetStream()
            raw_message = stream.ReadText()
            stream.Close()

        unfolded = unfold_headers(raw_message)
        header_excerpt = attachment_header_excerpt(raw_message)
        assert "filename*=" in unfolded and expected_percent in unfolded, header_excerpt
        assert "name*=" in unfolded and expected_percent in unfolded, header_excerpt
        assert f'filename="{expected_word}"' in unfolded, header_excerpt
        assert "??" not in header_excerpt, header_excerpt
        assert KOREAN_FILE_NAME not in unfolded

        parsed_message = Parser(policy=policy.default).parsestr(raw_message)
        attachment_names = [
            part.get_filename()
            for part in parsed_message.walk()
            if part.get_content_disposition() == "attachment"
        ]
        assert attachment_names == [KOREAN_FILE_NAME], (
            f"Decoded attachment names: {attachment_names}\n{header_excerpt}"
        )

        print("PASS: PowerPoint executed the v1.2.4 attachment-header VBA functions")
        print("PASS: the shipping VBA attachment helper produced the serialized CDO part")
        print("PASS: a MIME parser decoded the attachment back to the exact Korean name")
    finally:
        if macro_source is not None:
            macro_source.Close()
        powerpoint.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--source-pptm",
        required=True,
        help="Signing-source PPTM containing the VBA project to test.",
    )
    args = parser.parse_args()
    main(args.source_pptm)
