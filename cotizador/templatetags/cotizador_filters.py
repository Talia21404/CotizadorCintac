from django import template

from ..services import clp

register = template.Library()


@register.filter
def clp_filter(value):
    return clp(value)


register.filter("clp", clp_filter)
register.filter("usd", lambda x: "US$ " + clp(x))
register.filter("kg", lambda x: clp(x) + " kg")