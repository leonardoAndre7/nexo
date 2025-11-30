from django.apps import AppConfig


class NexoConfig(AppConfig):
    default_auto_field = 'django.db.models.BigAutoField'
    name = 'nexo'
    
    def ready(self):
        import nexo.signals  # Asegúrate de que las señales se registren
        
        
        
