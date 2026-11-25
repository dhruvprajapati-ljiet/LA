"""Extra HTTP security headers for enterprise / compliance review."""


class EnterpriseSecurityHeadersMiddleware:
    """
    Complements Django SecurityMiddleware.
    Safe defaults; override with SECURITY_PERMISSIONS_POLICY env if needed.
    """

    def __init__(self, get_response):
        self.get_response = get_response

    def __call__(self, request):
        response = self.get_response(request)
        # Reduce clickjacking / MIME sniffing already handled by Django when DEBUG=False;
        # add cross-cutting headers for all responses.
        response.setdefault('X-Content-Type-Options', 'nosniff')
        response.setdefault('Referrer-Policy', 'same-origin')
        response.setdefault(
            'Permissions-Policy',
            'geolocation=(), microphone=(), camera=(), payment=()',
        )
        # Do not advertise Django/tech stack in custom headers.
        if 'X-Powered-By' in response:
            del response['X-Powered-By']
        return response
