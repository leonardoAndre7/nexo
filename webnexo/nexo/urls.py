from django.urls import path
from . import views
from .views import logout, editar_asesor, eliminar_asesor, sync_sheets_to_db

urlpatterns = [
 
      
    path('', views.home, name='home'),  
    path('asesor/', views.registrar_asesor, name='registro_asesor'),
    path("google-auth/", views.google_auth, name="google_auth"),
    path('oauth2callback', views.oauth_callback, name='oauth2callback'),
    path('login/', views.login_view, name='login'),
    path('menu/', views.menu, name='menu'),
    path('lista-asesores/', views.lista_asesores, name='lista_asesores'),  # Página de lista de asesores
    path('logout/', logout, name='logout'),
    path('asesores/editar/<cod_asesor>/', views.editar_asesor, name='editar_asesor'),
    path('asesores/eliminar/<cod_asesor>/', views.eliminar_asesor, name='eliminar_asesor'),
    path("asesores/sync/", sync_sheets_to_db, name="sync_asesores"),
    
    path('ventas/', views.lista_ventas, name='lista_ventas'),
    path('ventas/crear/', views.registrar_venta, name='registrar_venta'),
    path('ventas/editar/<str:cod_venta>/', views.editar_venta, name='editar_venta'),
    path('ventas/eliminar/<str:cod_venta>/', views.eliminar_venta, name='eliminar_venta'),

    path("equipos/", views.equipos_view, name="equipos"),
    path("equipos/editar/<str:cod_equipo>/", views.editar_equipo, name="editar_equipo"),
    path("equipos/eliminar/<str:cod_equipo>/", views.eliminar_equipo, name="eliminar_equipo"),

    
    path("asesores/cargar-excel/", views.cargar_excel_asesores, name="cargar_excel_asesores"),
    path("asesores/reporte-excel/", views.reporte_excel_asesores, name="reporte_excel_asesores"),
    path("asesores/reporte-pdf/", views.reporte_pdf_asesores, name="reporte_pdf_asesores"),

]

