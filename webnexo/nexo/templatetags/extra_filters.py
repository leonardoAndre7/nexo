from django import template

register = template.Library()

@register.filter
def split(value, sep=','):
    """Divide un string en una lista usando el separador indicado."""
    if value:
        return [v.strip() for v in value.split(sep)]
    return []
