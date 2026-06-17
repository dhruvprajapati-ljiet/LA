from django.contrib import admin
from django.http import HttpResponseNotFound, JsonResponse
from django.urls import path, include
from django.conf import settings
from django.conf.urls.static import static


def health_check(request):
    """Health check endpoint for load balancers and monitoring."""
    return JsonResponse({'status': 'ok', 'app': 'LJIET_Attendance'})


def admin_path_gone(request, extra=None):
    """Old /admin/ URL disabled for security — use the configured admin path instead."""
    return HttpResponseNotFound()


urlpatterns = [
    path('health/', health_check),
    path('dhoni/', admin.site.urls),
    path('admin/', admin_path_gone),
    path('admin/<path:extra>', admin_path_gone),
    path('portal/', include('core.urls')),
    path('', include('accounts.urls')),
]

if settings.DEBUG:
    urlpatterns += static(settings.MEDIA_URL, document_root=settings.MEDIA_ROOT)

handler404 = 'core.views.handler404'
handler500 = 'core.views.handler500'
