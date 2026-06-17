from django.contrib import admin
from .models import UserRole

@admin.register(UserRole)
class UserRoleAdmin(admin.ModelAdmin):
    list_display = (
        'user', 'role', 'department', 'semester_name',
        'managed_institute_semester', 'admission_year',
    )
    list_filter = ('role', 'admission_year')
    search_fields = ('user__username', 'semester_name')
    raw_id_fields = ('department', 'managed_institute_semester', 'admission_year')
