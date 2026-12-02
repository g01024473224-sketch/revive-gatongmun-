"""Receive XLSX files over the authenticated Streamlit session."""

import base64
import binascii
from io import BytesIO
from pathlib import Path

import streamlit as st
from streamlit.components.v1 import declare_component

FILE_LIMIT = 50 * 1024 * 1024
CHUNK_LIMIT = 1024 * 1024
TOTAL_LIMIT = 200 * 1024 * 1024
excel_picker = declare_component(
    "office_excel_picker", path=str(Path(__file__).with_name("office_excel_picker"))
)


def receive_excel_packet(state, packet, multiple):
    action = packet.get("action")
    if action == "remove":
        state["files"].pop(packet["name"], None)
        return
    if action not in ("start", "chunk", "finish", "upload"):
        raise ValueError("파일 전송 요청을 확인해 주세요.")

    # 한 조각에 들어가는 파일은 시작부터 저장 확인까지 한 번의 요청으로 처리한다.
    if action in ("start", "upload"):
        name, size = packet["name"], packet["size"]
        if (
            not isinstance(name, str)
            or len(name) > 255
            or not name.lower().endswith(".xlsx")
            or any(char in name for char in "/\\")
            or any(ord(char) < 32 for char in name)
        ):
            raise ValueError("올바른 .xlsx 파일을 선택해 주세요.")
        if type(size) is not int or not 0 < size <= FILE_LIMIT:
            raise ValueError("파일은 한 개당 50MB까지 올릴 수 있습니다.")
        retained = sum(
            file.getbuffer().nbytes for old_name, file in state["files"].items()
            if multiple and old_name != name
        )
        if retained + size > TOTAL_LIMIT:
            raise ValueError("파일 합계가 200MB를 넘습니다. 일부 파일을 빼고 다시 시도해 주세요.")
        file = BytesIO()
        file.name = name
        state["pending"] = (file, size)
    if action in ("chunk", "upload"):
        file, size = state["pending"]
        data = packet["data"]
        if not isinstance(data, str) or len(data) > 4 * ((CHUNK_LIMIT + 2) // 3):
            raise ValueError("파일 전송 크기가 올바르지 않습니다.")
        chunk = base64.b64decode(data, validate=True)
        if not chunk or len(chunk) > CHUNK_LIMIT or file.tell() + len(chunk) > size:
            raise ValueError("파일 전송 크기가 올바르지 않습니다.")
        file.write(chunk)
    if action in ("finish", "upload"):
        file, size = state["pending"]
        if file.tell() != size:
            raise ValueError("파일이 끝까지 전송되지 않았습니다. 다시 선택해 주세요.")
        file.seek(0)
        if not multiple:
            state["files"].clear()
        state["files"][file.name] = file
        state["pending"] = None


def office_excel_upload(label, *, key, multiple=False):
    state = st.session_state.setdefault(
        f"{key}_transfer", {"files": {}, "pending": None, "ack": None}
    )
    packet = st.session_state.get(key)
    if isinstance(packet, dict):
        packet_id = packet.get("id")
        if isinstance(packet_id, str) and packet_id != (state["ack"] or {}).get("id"):
            error = None
            try:
                receive_excel_packet(state, packet, multiple)
            except (KeyError, TypeError, binascii.Error):
                error = "파일을 전송할 수 없습니다. 다시 선택해 주세요."
            except ValueError as exc:
                error = str(exc)
            if error:
                state["pending"] = None
            state["ack"] = {"id": packet_id, "error": error}
    excel_picker(
        label=label, multiple=multiple, files=list(state["files"]), ack=state["ack"],
        limit=FILE_LIMIT, chunk_size=CHUNK_LIMIT, key=key, default=None,
    )
    files = list(state["files"].values())
    return files if multiple else (files[0] if files else None)
