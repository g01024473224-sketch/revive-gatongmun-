"""Accept a single-use, signed OFFICE login for this Streamlit session."""

from base64 import urlsafe_b64decode
from pathlib import Path
import secrets

import jwt
import streamlit as st
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey
from streamlit.components.v1 import declare_component

OFFICE_ORIGIN = "https://revive-math-office.isaaccha.chatgpt.site"
CLOUDFLARE_OFFICE_ORIGIN = "https://revive.whalescompany.kr"
GENERATOR_ORIGIN = "https://revive-gatongmun.streamlit.app"
OFFICE_PUBLIC_KEY = Ed25519PublicKey.from_public_bytes(
    urlsafe_b64decode("fgu0ZUKjUd5ZJd9aKU2T_4bMZMOoYkUIHS0To5zrrtY=")
)
CLOUDFLARE_OFFICE_PUBLIC_KEY = Ed25519PublicKey.from_public_bytes(
    urlsafe_b64decode("y-dsh0lbTQ5XOBMQ_F7ZxOI9rWfz-C16_sBC8uoySDw=")
)
office_bridge = declare_component(
    "office_sign_in", path=str(Path(__file__).with_name("office_sign_in"))
)


def office_keys() -> dict[str, Ed25519PublicKey]:
    return {OFFICE_ORIGIN: OFFICE_PUBLIC_KEY, CLOUDFLARE_OFFICE_ORIGIN: CLOUDFLARE_OFFICE_PUBLIC_KEY}


def verified_office_subject(token: str, challenge: str) -> str | None:
    if not isinstance(token, str) or len(token) > 2048:
        return None
    try:
        issuer = jwt.decode(token, options={"verify_signature": False}).get("iss")
        key = office_keys().get(issuer) if isinstance(issuer, str) else None
        if key is None:
            return None
        claims = jwt.decode(
            token,
            key,
            algorithms=["EdDSA"],
            issuer=issuer,
            audience=GENERATOR_ORIGIN,
            options={"require": ["iss", "aud", "sub", "iat", "exp", "nonce"]},
        )
    except jwt.InvalidTokenError:
        return None
    if claims["nonce"] != challenge or not claims["sub"]:
        return None
    return claims["sub"]


def office_sign_in() -> str | None:
    subject = st.session_state.get("office_sso_subject")
    if not subject and "office_sso_challenge" not in st.session_state:
        st.session_state["office_sso_challenge"] = secrets.token_urlsafe(32)
    challenge = st.session_state.get("office_sso_challenge")
    token = office_bridge(
        office_origins=list(office_keys()),
        challenge=challenge,
        authenticated=bool(subject),
        key="office_sign_in",
        default=None,
    )
    if not subject and token:
        subject = verified_office_subject(token, challenge)
        if subject:
            st.session_state["office_sso_subject"] = subject
            del st.session_state["office_sso_challenge"]
            st.rerun()
    return subject
