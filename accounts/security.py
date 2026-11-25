"""
Auth hardening helpers for enterprise / third-party security review.

Uses Django cache (FileBasedCache on PA) so limits apply across uWSGI workers.
"""
from __future__ import annotations

import hashlib

from django.core.cache import cache


# Failed login / password-change attempts per IP (and per username for login).
LOGIN_MAX_ATTEMPTS = 8
LOGIN_WINDOW_SECONDS = 15 * 60
PASSWORD_CHANGE_MAX_ATTEMPTS = 8
PASSWORD_CHANGE_WINDOW_SECONDS = 15 * 60


def _client_ip(request) -> str:
    forwarded = (request.META.get('HTTP_X_FORWARDED_FOR') or '').split(',')[0].strip()
    if forwarded:
        return forwarded[:64]
    return (request.META.get('REMOTE_ADDR') or 'unknown')[:64]


def _key(*parts: str) -> str:
    raw = '|'.join(parts)
    digest = hashlib.sha256(raw.encode('utf-8')).hexdigest()[:40]
    return f'auth_rl:{digest}'


def login_is_blocked(request, username: str) -> bool:
    ip = _client_ip(request)
    user_key = (username or '').strip().lower()[:150]
    ip_count = cache.get(_key('login', 'ip', ip), 0) or 0
    user_count = cache.get(_key('login', 'user', user_key), 0) or 0 if user_key else 0
    return ip_count >= LOGIN_MAX_ATTEMPTS or user_count >= LOGIN_MAX_ATTEMPTS


def login_register_failure(request, username: str) -> None:
    ip = _client_ip(request)
    user_key = (username or '').strip().lower()[:150]
    ip_k = _key('login', 'ip', ip)
    cache.set(ip_k, (cache.get(ip_k, 0) or 0) + 1, LOGIN_WINDOW_SECONDS)
    if user_key:
        uk = _key('login', 'user', user_key)
        cache.set(uk, (cache.get(uk, 0) or 0) + 1, LOGIN_WINDOW_SECONDS)


def login_clear_failures(request, username: str) -> None:
    ip = _client_ip(request)
    user_key = (username or '').strip().lower()[:150]
    cache.delete(_key('login', 'ip', ip))
    if user_key:
        cache.delete(_key('login', 'user', user_key))


def password_change_is_blocked(request) -> bool:
    ip = _client_ip(request)
    return (cache.get(_key('pwchange', 'ip', ip), 0) or 0) >= PASSWORD_CHANGE_MAX_ATTEMPTS


def password_change_register_failure(request) -> None:
    ip = _client_ip(request)
    k = _key('pwchange', 'ip', ip)
    cache.set(k, (cache.get(k, 0) or 0) + 1, PASSWORD_CHANGE_WINDOW_SECONDS)


def password_change_clear_failures(request) -> None:
    cache.delete(_key('pwchange', 'ip', _client_ip(request)))
