from django import forms
from .models import Asesor, Venta

class AsesorForm(forms.ModelForm):
    class Meta:
        model = Asesor
        fields = '__all__'
        

class VentaForm(forms.ModelForm):
    class Meta:
        model = Venta
        fields = '__all__'