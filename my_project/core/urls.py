from django.urls import path
from . import views
from django.contrib.auth import views as auth_views

urlpatterns = [
    path('', views.requests_list, name='requests_list'),
    path('my/', views.my_requests, name='my_requests'),
    path('stats/', views.statistics_view, name='statistics'),
    path('create/', views.create_request, name='create_request'),
    path('edit/<int:id>/', views.edit_request, name='edit_request'),
    path('delete/<int:id>/', views.delete_request, name='delete_request'),
    path('export/', views.export_to_excel, name='export_to_excel'),
    path('pdf/<int:id>/', views.export_to_pdf, name='export_to_pdf'),
    
    # Наша кастомная страница входа (не требует is_staff)
    path('login/', views.custom_login, name='login'),
    path('logout/', views.logout_view, name='logout'),
]