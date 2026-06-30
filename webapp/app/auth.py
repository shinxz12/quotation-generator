import hmac
import secrets

from fastapi import HTTPException, Request


def verify_password(candidate, expected):
    return hmac.compare_digest((candidate or "").encode(), expected.encode())


def require_login(request: Request):
    if not request.session.get("authenticated"):
        raise HTTPException(status_code=303, headers={"Location": "/login"})


def csrf_token(request: Request):
    token = request.session.get("csrf")
    if not token:
        token = secrets.token_urlsafe(24)
        request.session["csrf"] = token
    return token


def verify_csrf(request: Request, token):
    expected = request.session.get("csrf", "")
    if not hmac.compare_digest((token or "").encode(), expected.encode()):
        raise HTTPException(status_code=403, detail="CSRF token không hợp lệ")

