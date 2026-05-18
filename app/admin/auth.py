"""Admin session authentication."""

from __future__ import annotations

import os
from functools import wraps

from flask import jsonify, redirect, request, session, url_for

ADMIN_SESSION_KEY = "admin_authenticated"
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "jiblocr")


def verify_admin_password(password: str) -> bool:
    return password == ADMIN_PASSWORD


def is_admin_authenticated() -> bool:
    return bool(session.get(ADMIN_SESSION_KEY))


def login_admin() -> None:
    session[ADMIN_SESSION_KEY] = True
    session.permanent = True


def logout_admin() -> None:
    session.pop(ADMIN_SESSION_KEY, None)


def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not is_admin_authenticated():
            if request.path.startswith("/admin/api/"):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for("admin.login"))
        return view(*args, **kwargs)

    return wrapped
