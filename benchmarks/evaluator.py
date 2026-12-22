"""Strict cell and preservation checks. No QuickFill imports."""

from decimal import Decimal

from openpyxl import load_workbook


def require(ok, reason):
    if not ok:
        raise ValueError(reason)


def number(value):
    return type(value) in (int, float, Decimal) and Decimal(str(value)).is_finite()


def compare(expected, actual, tolerance=0):
    """Exact key set, types and cents. Blank is never numeric zero."""
    errors = []
    for key in sorted(expected.keys() | actual.keys()):
        want, got = expected.get(key), actual.get(key)
        diff = None
        if number(want) and number(got):
            diff = Decimal(str(got)) - Decimal(str(want))
            ok = abs(diff) <= tolerance
            if not tolerance:
                ok = ok and diff == 0 and Decimal(str(want)) % Decimal("0.01") == 0
        else:
            ok = isinstance(want, str) and bool(want) and want == got
        if not ok or key not in expected or key not in actual:
            errors.append(dict(target=key, expected=want, actual=got, diff=diff))
    return errors


def evaluate(result, expected, actual, tolerance=0, metric="cells"):
    errors = compare(expected, actual, tolerance)
    correct = len(expected) - sum(e["target"] in expected for e in errors)
    result[metric] = [correct, len(expected)]
    if errors:
        result["errors"] = errors
        raise ValueError(f"{metric} mismatch: {errors[0]['target']}")


def cell(book, key):
    sheet, addr = key.rsplit("!", 1)
    return book[sheet][addr]


def check_template(book, layout, case):
    for key in case["expected"]["values"]:
        target = cell(book, key)
        sheet = target.parent
        if sheet.title == "目录":
            registered = target.coordinate in layout["toc"].values()
        else:
            ranges = layout["tables"][sheet.title]["ranges"]
            registered = any(a <= target.row <= b and target.column_letter in cols.split(",")
                             for a, b, cols, _ in ranges)
        require(registered and target.value is None
                and target.coordinate not in sheet.merged_cells, f"unsafe target: {key}")
    for key in case["expected"]["totals"]:
        require(cell(book, key).data_type == "f", f"missing check formula: {key}")


def snapshot(book, targets):
    formulas, constants, structure = {}, {}, {"sheets": tuple(book.sheetnames)}
    for sheet in book:
        name = sheet.title
        structure[name, "state"] = sheet.sheet_state
        structure[name, "merges"] = sorted(map(str, sheet.merged_cells.ranges))
        structure[name, "hiddenRows"] = sorted(k for k, d in sheet.row_dimensions.items() if d.hidden)
        structure[name, "hiddenColumns"] = sorted(
            (d.min, d.max) for d in sheet.column_dimensions.values() if d.hidden)
        for row in sheet:
            for c in row:
                if c.value is None:
                    continue
                key = f"{name}!{c.coordinate}"
                if c.data_type == "f":
                    formulas[key] = c.value if isinstance(c.value, str) else vars(c.value)
                elif key not in targets:
                    constants[key] = (c.data_type, c.value)
    return dict(formula=formulas, const=constants, struct=structure)


def delivery(result, template, output, values, totals):
    original = load_workbook(template, keep_links=False)
    saved = load_workbook(output, keep_links=False)
    cached = load_workbook(output, read_only=True, data_only=True, keep_links=False)
    try:
        before, after = snapshot(original, values), snapshot(saved, values)
        for kind in before:
            keys = before[kind].keys() | after[kind].keys()
            wrong = [k for k in keys if before[kind].get(k) != after[kind].get(k)]
            result[kind] = [len(keys) - len(wrong), len(keys)]
            if wrong:
                raise ValueError(f"{kind} changed at {wrong[0]}")
        evaluate(result, values, {k: cell(saved, k).value for k in values})
        evaluate(result, totals, {k: cell(cached, k).value for k in totals}, metric="totals")
    finally:
        for book in (original, saved, cached):
            book.close()


def calibrate(expected, gold, tolerance=0):
    """Mutate candidate and key separately. Never derive the submission from the key."""
    target = next(iter(gold))
    value = gold[target]
    wrong = value + Decimal("0.01") + tolerance if number(value) else value + "X"
    return {
        "gold": not compare(expected, gold, tolerance),
        "blank": bool(compare(expected, dict.fromkeys(gold), tolerance)),
        "mutation": bool(compare(expected, {**gold, target: wrong}, tolerance)),
        "red": bool(compare({**expected, target: wrong}, gold, tolerance)),
    }
