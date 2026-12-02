from base64 import b64encode

import pytest

from office_excel_upload import FILE_LIMIT, receive_excel_packet


def test_office_upload_joins_chunks_and_prevents_partial_files():
    state = {"files": {}, "pending": None}
    name = "매쓰플랫_중1.xlsx"
    receive_excel_packet(state, {"action": "start", "name": name, "size": 6}, True)
    receive_excel_packet(state, {"action": "chunk", "data": b64encode(b"ABC").decode()}, True)
    assert not state["files"]
    with pytest.raises(ValueError, match="끝까지"):
        receive_excel_packet(state, {"action": "finish"}, True)
    receive_excel_packet(state, {"action": "chunk", "data": b64encode(b"XYZ").decode()}, True)
    receive_excel_packet(state, {"action": "finish"}, True)
    assert state["files"][name].getbuffer().tobytes() == b"ABCXYZ"
    assert state["pending"] is None
    receive_excel_packet(state, {"action": "remove", "name": name}, True)
    assert not state["files"]


def test_office_upload_rejects_bad_filenames_and_replaces_single_file():
    state = {"files": {}, "pending": None}
    for name, size in [("../sample.xlsx", 3), ("sample.csv", 3), ("sample.xlsx", FILE_LIMIT + 1)]:
        with pytest.raises(ValueError):
            receive_excel_packet(state, {"action": "start", "name": name, "size": size}, False)
    for name in ("첫 진도계획표.xlsx", "다음 진도계획표.xlsx"):
        receive_excel_packet(state, {"action": "start", "name": name, "size": 3}, False)
        receive_excel_packet(state, {"action": "chunk", "data": "QUJD"}, False)
        receive_excel_packet(state, {"action": "finish"}, False)
    assert list(state["files"]) == ["다음 진도계획표.xlsx"]


def test_small_upload_completes_in_one_packet_and_keeps_previous_file_on_error():
    state = {"files": {}, "pending": None}
    packet = {"action": "upload", "name": "매쓰플랫_중1.xlsx", "size": 3, "data": "QUJD"}
    receive_excel_packet(state, packet, True)
    assert state["pending"] is None
    assert state["files"][packet["name"]].getvalue() == b"ABC"

    with pytest.raises(ValueError, match="끝까지"):
        receive_excel_packet(state, {**packet, "size": 4, "data": "WFla"}, True)
    assert state["files"][packet["name"]].getvalue() == b"ABC"
