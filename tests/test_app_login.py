from pathlib import Path

from streamlit.testing.v1 import AppTest
from streamlit_authenticator import Hasher


def test_first_login_with_streamlit_secrets():
    app_path = Path(__file__).resolve().parents[1] / "app.py"
    app = AppTest.from_file(str(app_path), default_timeout=20)
    password = "test-only-password"
    app.secrets["auth"] = {
        "credentials": {
            "usernames": {
                "test_teacher": {"name": "Test Teacher", "password": Hasher.hash(password)},
            },
        },
        "cookie": {
            "name": "test_login",
            "key": "test-only-cookie-signing-key-for-tests",
            "expiry_days": 1,
        },
    }

    app.run()
    assert not app.exception
    assert not app.title

    app.text_input[0].set_value("test_teacher")
    app.text_input[1].set_value(password)
    app.button[0].click().run()

    assert not app.exception
    assert app.session_state["authentication_status"] is True
    assert any("가통문 자동 생성기" in title.value for title in app.title)
