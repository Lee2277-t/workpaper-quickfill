"""Read-only tie-out for EQ fixed asset cards, detail, summary and balance sheet."""

from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from .errors import _FillError, _fail
from .subjects import _parse_period_end


DETAIL = "固定资产、累计折旧、减值准备明细表"
SUMMARY = "固定资产审定表"
STATEMENT = "资产负债表"


def _check(ok, message):
    if not ok:
        _fail("eq_mismatch", message)


def _text(value):
    return str(value).strip() if value is not None else ""


def _sheets(path, *names):
    # Read the stored values only. Never launch Excel or follow external links.
    from openpyxl import load_workbook
    from python_calamine import CalamineWorkbook

    path = Path(path).expanduser()
    suffix = path.suffix.lower()
    _check(path.is_file() and suffix in (".xls", ".xlsx"), "请提供可读取的 xls 或 xlsx 文件。")
    if suffix == ".xls":
        with CalamineWorkbook.from_path(str(path)) as book:
            return _select(book.sheet_names, names, lambda k: book.get_sheet_by_name(k).to_python(
                skip_empty_area=False))
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        return _select(book.sheetnames, names, lambda k: list(book[k].values))
    finally:
        book.close()


def _select(available, names, read):
    _check(names or len(available) == 1, "卡片台账应只有一个工作表。")
    _check(all(name in available for name in names), "缺少 EQ 明细表、审定表或资产负债表。")
    return [read(k) for k in names or available]


def _amount(value, label, *, optional=False):
    if optional and value in (None, ""):
        return 0
    _check(type(value) in (int, float), label + " 缺少数值或公式缓存。")
    # Excel's stored sums can differ from an exact cent by less than 0.0001 cent.
    scaled = Decimal(str(value)) * 100
    _check(abs(scaled - round(scaled)) <= Decimal("0.0001") and abs(scaled) < 10**15,
           label + " 金额精度不符合分。")
    return round(scaled)


def _footer(rows, label):
    indexes = [i for i, r in enumerate(rows) if _text(r[0]) == "合计"]
    _check(len(indexes) == 1, label + " 需要唯一合计行。")
    return indexes[0]


def _cards(rows, end, stats):
    head = rows[1]
    _check([_text(head[i]) for i in (0, 1, 2, 3, 4, 5, 8, 20)] ==
           ["卡片编号", "资产编号", "资产名称", "资产类别", "资产原值", "累计折旧", "净值", "使用状况"],
           "卡片表头与支持的格式不符。")
    footer = _footer(rows, "卡片")
    _check(not any(any(_text(x) for x in r) for r in rows[footer + 1:]), "卡片合计行之后仍有数据。")
    active, seen, numbers = {}, set(), set()
    amounts = (4, 5, 8)
    for i, row in enumerate(rows[2:footer], 3):
        label = f"卡片第 {i} 行"
        number, key, name, category = map(_text, row[:4])
        _check(number and number not in numbers and key and key not in seen and isinstance(row[1], str),
               label + " 卡片编号或资产编号缺失、重复，资产编号须为文本。")
        seen.add(key)
        numbers.add(number)
        cost, dep, net = (_amount(row[j], label) for j in amounts)
        _check(cost - dep == net and 0 <= dep <= cost, label + " 原值、累计折旧与净值不符。")
        status = _text(row[20])
        if not status and cost == dep == net == 0:
            continue
        _check(status == "在用" and name and category, label + " 使用状况或名称、类别需复核。")
        if _text(head[11]) == "开始使用日期":
            start = row[11]
            if isinstance(start, datetime):
                start = start.date()
            _check(isinstance(start, date) and start <= end, label + " 开始使用日期缺失或晚于截止日。")
        active[key] = (name, category, cost, dep, net)
    _check(active, "缺少在用卡片。")
    for j, col in enumerate(amounts, 2):
        _check(sum(v[j] for v in active.values()) == _amount(rows[footer][col], "卡片合计"),
               "卡片明细与合计不符。")
    stats.update(cards=len(seen), active=len(active), blankStatusZero=len(seen) - len(active))
    return active


def _detail(rows, active, stats):
    _check(list(map(_text, rows[3][1:4])) == ["资产名称", "资产类别", "资产编号"] and
           list(map(_text, rows[4][11:33])) == [
               "期初原值", "本期增加", "本期减少", "期末原值",
               "期初累计折旧", "本期增加", "本期减少", "期末累计折旧",
               "期初减值准备", "本期增加", "本期减少", "期末减值准备",
               *(["本期增加", "本期减少"] * 3), "原值", "累计折旧", "减值准备", "净值"],
           "固定资产明细表列顺序与支持的格式不符。")
    footer = _footer(rows, "明细表")
    _check(not any(_text(r[3]) for r in rows[footer + 1:]), "明细合计行之后仍有资产编号。")
    seen, totals = set(), [0] * 22
    full = partial = additions = different = 0
    for i, row in enumerate(rows[5:footer], 6):
        label = f"明细第 {i} 行"
        name, category, key = map(_text, row[1:4])
        if not key and not name and not category and not any(row[11:33]):
            continue
        _check(key and name and category and isinstance(row[3], str) and key not in seen,
               label + " 资产编号须为唯一文本，名称和类别不能为空。")
        seen.add(key)
        v = [_amount(x, label, optional=j not in (3, 7, 11, 18, 19, 20, 21))
             for j, x in enumerate(row[11:33])]
        for k in range(3):
            start, inc, dec, end = v[4*k:4*k+4]
            _check(start + inc - dec == end and end + v[12+2*k] - v[13+2*k] == v[18+k],
                   label + " 原值、折旧或减值的增减与结存不符。")
        _check(v[18] - v[19] - v[20] == v[21], label + " 审定净值不符。")
        additions += v[1] != 0
        if v[2] > 0 and v[3] == 0:
            _check(not any(v[j] for j in (7, 11, 18, 19, 20)) and key not in active,
                   label + " 全额减少后仍有余额或在用卡片。")
            full += 1
        else:
            _check(key in active, label + " 缺少对应在用卡片。")
            asset, source_category, cost, dep, net = active.pop(key)
            _check((asset, cost, dep, net) == (name, v[3], v[7], v[3] - v[7]),
                   label + " 名称、原值、累计折旧或净值与卡片不符。")
            different += source_category != category
            partial += v[2] > 0
        totals = [a + b for a, b in zip(totals, v)]
    _check(not active, f"有 {len(active)} 张在用卡片未出现在明细中。")
    _check(totals == [_amount(x, "明细合计") for x in rows[footer][11:33]],
           "明细 L 至 AG 列合计与逐行汇总不符。")
    stats.update(details=len(seen), additions=additions, fullReductions=full,
                 partialReductions=partial, categoryDifferences=different)
    return totals

def _entity(value, label):
    title, _, name = _text(value).replace("：", ":").partition(":")
    _check(title.strip() == label and name.strip(), "缺少编制单位或被审计单位。")
    return name.strip()


def _context(detail, summary, report, end):
    _check(_entity(detail[1][0], "被审计单位") == _entity(summary[1][1], "被审计单位") ==
           _entity(report[1][1], "编制单位"), "明细、审定表和报表的主体不一致。")
    period = _text(summary[2][1]).replace("：", ":").partition(":")[2]
    cutoff = detail[2][2]
    if isinstance(cutoff, datetime):
        cutoff = cutoff.date()
    _check(_parse_period_end(_text(cutoff)) == _parse_period_end(period) == end and
           _text(report[2][4]) == f"{end.year}年" and _text(report[2][5]) == f"{end.month}月",
           "明细、审定表或报表期间与截止日不符。")
    _check(_text(report[2][8]).replace("：", ":") == "单位:元" and
           list(map(_text, report[3][3:5])) == ["年初数", "期末数"],
           "资产负债表单位或年初、期末列不符。")


def _tie_out(t, summary, report):
    for k, label in enumerate(("一、原价", "二、累计折旧", "三、减值准备")):
        row = summary[5 + 8*k]
        start, inc, dec, end = t[4*k:4*k+4]
        debit, credit = (dec, inc) if k else (inc, dec)
        _check(_text(row[1]) == label and
               [_amount(row[j], label) for j in (2, 3, 4, 5, 12)] ==
               [start, debit, credit, end, t[18+k]], f"审定表第 {6 + 8*k} 行与明细汇总不符。")
    net = (t[0] - t[4], t[3] - t[7])
    _check(_text(summary[29][1]) == "四、账面价值" and
           [_amount(summary[29][j], "审定表账面价值") for j in (2, 5, 12)] ==
           [net[0] - t[8], net[1] - t[11], t[21]], "审定表账面价值与明细不符。")
    rows = [r for r in report if _text(r[1]) == "固定资产净值"]
    _check(len(rows) == 1, "报表需要唯一的固定资产净值行。")
    _check(tuple(_amount(x, "报表固定资产净值") for x in rows[0][3:5]) == net,
           "报表固定资产净值与未审原值减累计折旧不符。")


def check_eq_from_args(args):
    payload = {"command": "check-eq", "scope": "stored_value_tieout", "deliveryVerified": False}
    stats = {}
    try:
        end = _parse_period_end(args.period_end, "截止日")
        detail, summary = _sheets(args.workpaper, DETAIL, SUMMARY)
        report, = _sheets(args.statement, STATEMENT)
        _context(detail, summary, report, end)
        cards, = _sheets(args.cards)
        totals = _detail(detail, _cards(cards, end, stats), stats)
        _tie_out(totals, summary, report)
    except _FillError as exc:
        failure = {"type": exc.failure_type, "message": exc.message}
    except Exception as exc:
        # Parser errors may contain private paths or cell contents.
        failure = {"type": "eq_input_invalid", "message": f"无法读取文件或表格结构不完整（{type(exc).__name__}）。"}
    else:
        return {**payload, "passed": True, "exitCode": 0, "stats": stats,
                "review": ["仅核对已保存的数值，未重算公式。请确认卡片所属主体和导出期间。",
                           "复核类别归并、增减凭证、折旧政策、权属与盘点。未进行交付验收。"]}
    return {**payload, "passed": False, "exitCode": 2, "failures": [failure]}
