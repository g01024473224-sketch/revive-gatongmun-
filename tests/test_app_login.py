from pathlib import Path
import time

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
import jwt
from streamlit.testing.v1 import AppTest
from streamlit_authenticator import Hasher

import office_sso

APP_PATH = Path(__file__).resolve().parents[1] / "app.py"


def test_first_login_with_streamlit_secrets():
    app = AppTest.from_file(str(APP_PATH), default_timeout=20)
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


def test_office_login_opens_generator_without_the_generator_account(monkeypatch):
    signing_key = Ed25519PrivateKey.generate()
    monkeypatch.setattr(office_sso, "OFFICE_PUBLIC_KEY", signing_key.public_key())

    def signed_token(challenge, expiry):
        now = int(time.time())
        return jwt.encode(
            {
                "iss": office_sso.OFFICE_ORIGIN,
                "aud": office_sso.GENERATOR_ORIGIN,
                "sub": "test-office-user",
                "nonce": challenge,
                "iat": now - 60,
                "exp": expiry,
            },
            signing_key,
            algorithm="EdDSA",
        )

    future = int(time.time()) + 60
    assert office_sso.verified_office_subject(signed_token("other-session", future), "this-session") is None
    assert office_sso.verified_office_subject(signed_token("this-session", 0), "this-session") is None

    def test_bridge(challenge, authenticated, **_):
        return None if authenticated else signed_token(challenge, future)

    monkeypatch.setattr(office_sso, "office_bridge", test_bridge)
    app = AppTest.from_file(str(APP_PATH), default_timeout=20).run()

    assert not app.exception
    assert app.session_state["office_sso_subject"] == "test-office-user"
    assert "office_sso_challenge" not in app.session_state
    assert not any(field.label == "Password" for field in app.text_input)
    assert any("가통문 자동 생성기" in title.value for title in app.title)
