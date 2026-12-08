"""Source arithmetic retained directly in the report cell."""

from decimal import Decimal


def numeric(value):
    number = Decimal(str(value))
    if not number.is_finite():
        raise ValueError("计算金额必须为有限数字")
    return format(number, "f")


def fact_expression(fact, fx):
    """Excel expression in RMB millions, preserving every period and coefficient."""
    parts = fact.get("bridge_segments", [])
    if parts:
        terms = []
        for part in parts:
            term = "(" + fact_expression(part, fx) + ")"
            weight = Decimal(str(part.get("coefficient", 1)))
            if weight != 1:
                term += "*(" + numeric(weight) + ")"
            terms.append(term)
        return "+".join(terms)
    expression = numeric(fact["value"])
    for multiplier in [fact["unit"], fx[fact["currency"]], fact.get("sign_multiplier", 1)]:
        value = Decimal(str(multiplier))
        if value != 1:
            expression += "*" + ("(" + numeric(value) + ")" if value < 0 else numeric(value))
    return expression + "/1000000"



def period_recipe(recipe, period):
    """A saved period override wins; default is explicitly provisional."""
    return recipe.get("periods", {}).get(period, recipe)
