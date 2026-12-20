"""Limited independent arithmetic check using supplied numbers, never Excel code."""
from decimal import Decimal, DecimalException, localcontext


def _num(text):
    value = Decimal(text)
    if not value.is_finite() or abs(value.adjusted()) > 308:
        raise ValueError
    return value


def _one(values):
    if len(values) != 1:
        raise ValueError
    return values[0]


class _Numbers:
    def __init__(self, tokens, inputs):
        # A space can be the Excel intersection operator. Adjacent operands
        # are rejected by the grammar even when whitespace is skipped.
        self.tokens = [t for t in tokens if t.type != "WHITE-SPACE"]
        self.inputs = inputs
        self.i = 0

    def peek(self):
        return self.tokens[self.i].value if self.i < len(self.tokens) else None

    def take(self):
        item = self.tokens[self.i]
        self.i += 1
        return item

    def expression(self, precedence=0):
        item = self.take()
        if item.subtype == "NUMBER":
            values = [_num(item.value)]
        elif item.subtype == "RANGE":
            cells = self.inputs[item.value]
            if any(c.kind != "number" for c in cells):
                raise ValueError
            values = [_num(c.value) for c in cells]
        elif item.type == "OPERATOR-PREFIX" and item.value in ("+", "-"):
            v = _one(self.expression(3))
            values = [-v if item.value == "-" else v]
        elif item.value == "(":
            values = self.expression()
            if self.take().value != ")":
                raise ValueError
        elif item.type == "FUNC" and item.value.upper() == "SUM(":
            total = Decimal(0)
            while True:
                total += sum(self.expression(), Decimal(0))
                delim = self.take().value
                if delim == ")":
                    break
                if delim != ",":
                    raise ValueError
            values = [total]
        else:
            raise ValueError
        ranks = {"+": 1, "-": 1, "*": 2, "/": 2, "%": 4}
        while ranks.get(self.peek(), -1) > precedence:
            op = self.take().value
            left = _one(values)
            if op == "%":
                values = [left / 100]
                continue
            right = _one(self.expression(ranks[op]))
            if op == "+":
                values = [left + right]
            elif op == "-":
                values = [left - right]
            elif op == "*":
                values = [left * right]
            else:
                values = [left / right]
        return values


def compare_number(n, cell):
    status = "no_saved_result"
    if cell.kind == "number":
        saved = _num(cell.value)
        tol = max(abs(n), abs(saved)) * Decimal("1e-12")
        status = "agrees" if abs(n - saved) <= tol else "differs"
    return {"basis": "direct_saved_numbers", "computed": str(n), "comparison": status}


def arithmetic_check(tokens, inputs, cell):
    """Check one step against input caches, not a full recalculation of the graph."""
    if len(tokens) > 256 or cell.kind not in ("number", "uncached"):
        return None
    try:
        with localcontext() as ctx:
            ctx.prec, ctx.Emax, ctx.Emin = 34, 308, -308
            parser = _Numbers(tokens, inputs)
            n = _one(parser.expression())
            if parser.peek() is not None or not n.is_finite():
                return None
            comparison = compare_number(n, cell)
            if sum(len(cells) for cells in inputs.values()) <= 30:
                parts = []
                for t in parser.tokens:
                    if t.subtype == "RANGE":
                        parts.append(", ".join(f"({c.value})" if c.value.startswith("-") else c.value
                                               for c in inputs[t.value]))
                    else:
                        parts.append(t.value)
                expression = "".join(parts)
                if len(expression) <= 500:
                    comparison["expression"] = expression
            return comparison
    except (KeyError, IndexError, TypeError, ValueError, DecimalException, RecursionError):
        return None
