
from django.urls import path
from . import views

urlpatterns = [

    # =====================================================
    # AUTHENTICATION
    # =====================================================
    path('', views.login_view, name='login'),
    path('register/', views.register_view, name='register'),
    path('dashboard/', views.dashboard, name='dashboard'),
    path('logout/', views.logout_view, name='logout'),

    # =====================================================
    # USER MANAGEMENT
    # =====================================================
    path('users/', views.user_list, name='user_list'),

    # =====================================================
    # ATTENDANCE UPLOAD 
    # =====================================================
    path(
        'attendance/upload/',
        views.attendance_upload,
        name='attendance_upload'
    ),

    # =====================================================
    # ATTENDANCE EXPORT
    # =====================================================
    path(
        'attendance/export/excel/',
        views.attendance_export_excel,
        name='attendance_export_excel'
    ),
    path(
        'attendance/export/csv/',
        views.attendance_export_csv,
        name='attendance_export_csv'
    ),

    # =====================================================
    # ATTENDANCE HISTORY
    # =====================================================
    path(
        'attendance/history/',
        views.attendance_history,
        name='attendance_history'
    ),
    path(
        'attendance/history/<int:upload_id>/',
        views.attendance_history_detail,
        name='attendance_history_detail'
    ),

    # =====================================================
    # EXPORT SPECIFIC ATTENDANCE HISTORY
    # =====================================================
    path(
        'attendance/history/<int:upload_id>/export/excel/',
        views.attendance_history_export_excel,
        name='attendance_history_export_excel'
    ),
    path(
        'attendance/history/<int:upload_id>/export/csv/',
        views.attendance_history_export_csv,
        name='attendance_history_export_csv'
    ),

    # =====================================================
    # ARCHIVE AND RESTORE ATTENDANCE HISTORY
    # =====================================================
    path(
        'attendance/history/delete/<int:upload_id>/',
        views.delete_attendance_upload,
        name='delete_attendance_upload'
    ),
    path(
        'attendance/history/restore/<int:upload_id>/',
        views.restore_attendance_upload,
        name='restore_attendance_upload'
    ),
]
