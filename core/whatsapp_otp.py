"""Send admission OTP via Meta WhatsApp Cloud API (or console in development)."""

from __future__ import annotations

import json
import logging
import urllib.error
import urllib.request

from django.conf import settings

logger = logging.getLogger(__name__)

_WHATSAPP_GRAPH_API_VERSION = 'v21.0'


def whatsapp_otp_configured() -> bool:
    token = (getattr(settings, 'WHATSAPP_ACCESS_TOKEN', '') or '').strip()
    phone_id = (getattr(settings, 'WHATSAPP_PHONE_NUMBER_ID', '') or '').strip()
    return bool(token and phone_id)


def whatsapp_otp_backend() -> str:
    """Return ``console`` or ``whatsapp``."""
    raw = (getattr(settings, 'WHATSAPP_OTP_BACKEND', 'auto') or 'auto').strip().lower()
    if raw == 'auto':
        return 'whatsapp' if whatsapp_otp_configured() else 'console'
    if raw in ('whatsapp', 'console'):
        return raw
    return 'console'


def send_whatsapp_otp(
    phone_e164_digits: str,
    otp: str,
    *,
    student_name: str = '',
) -> tuple[bool, str, dict]:
    """
    Send a 6-digit OTP to ``phone_e164_digits`` (e.g. ``919876543210``, no ``+``).

    Returns ``(ok, user_message, extra)``. ``extra`` may include ``dev_otp`` in console mode.
    """
    phone = ''.join(ch for ch in str(phone_e164_digits or '') if ch.isdigit())
    code = str(otp or '').strip()
    if not phone or len(code) != 6 or not code.isdigit():
        return False, 'Invalid phone or OTP.', {}

    backend = whatsapp_otp_backend()
    if backend == 'console':
        msg = (
            f'[WhatsApp OTP console] To {phone} — OTP {code}'
            + (f' ({student_name})' if student_name else '')
        )
        logger.info(msg)
        extra = {'dev_otp': code, 'backend': 'console'}
        return True, 'OTP sent (development mode — check server console).', extra

    token = (settings.WHATSAPP_ACCESS_TOKEN or '').strip()
    phone_id = (settings.WHATSAPP_PHONE_NUMBER_ID or '').strip()
    template_name = (getattr(settings, 'WHATSAPP_OTP_TEMPLATE_NAME', '') or 'ljiet_admission_otp').strip()
    template_lang = (getattr(settings, 'WHATSAPP_OTP_TEMPLATE_LANGUAGE', '') or 'en').strip()
    has_button = getattr(settings, 'WHATSAPP_OTP_TEMPLATE_HAS_BUTTON', True)

    url = f'https://graph.facebook.com/{_WHATSAPP_GRAPH_API_VERSION}/{phone_id}/messages'
    components: list[dict] = [
        {
            'type': 'body',
            'parameters': [{'type': 'text', 'text': code}],
        }
    ]
    if has_button:
        components.append(
            {
                'type': 'button',
                'sub_type': 'url',
                'index': '0',
                'parameters': [{'type': 'text', 'text': code}],
            }
        )
    payload = {
        'messaging_product': 'whatsapp',
        'to': phone,
        'type': 'template',
        'template': {
            'name': template_name,
            'language': {'code': template_lang},
            'components': components,
        },
    }
    body = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(
        url,
        data=body,
        method='POST',
        headers={
            'Authorization': f'Bearer {token}',
            'Content-Type': 'application/json',
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            raw = resp.read().decode('utf-8', errors='replace')
        data = json.loads(raw) if raw else {}
        logger.info('WhatsApp OTP sent to %s message_id=%s', phone[-4:], data.get('messages'))
        return True, 'OTP sent on WhatsApp. Enter the 6-digit code below.', {'backend': 'whatsapp'}
    except urllib.error.HTTPError as exc:
        err_body = exc.read().decode('utf-8', errors='replace')
        logger.error('WhatsApp OTP HTTP %s: %s', exc.code, err_body[:500])
        detail = ''
        try:
            err_json = json.loads(err_body)
            detail = str(
                err_json.get('error', {}).get('message')
                or err_json.get('error', {}).get('error_user_msg')
                or ''
            ).strip()
        except json.JSONDecodeError:
            detail = err_body[:200]
        user_msg = detail or 'Could not send WhatsApp OTP. Try again or contact admin.'
        return False, user_msg, {'backend': 'whatsapp', 'http_status': exc.code}
    except Exception as exc:
        logger.exception('WhatsApp OTP send failed: %s', exc)
        return False, 'Could not send WhatsApp OTP. Check server logs.', {'backend': 'whatsapp'}
