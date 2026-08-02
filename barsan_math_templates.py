from __future__ import annotations

import ast
import re
import unicodedata
from decimal import Decimal, getcontext
from typing import Any


getcontext().prec = 40
_DIGIT_TRANSLATION = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
_SCALES = {
    "هزار": Decimal("1000"),
    "میلیون": Decimal("1000000"),
    "میلیارد": Decimal("1000000000"),
}
_STOPWORDS = {"فرمول", "محاسبه", "محاسبات", "مقدار", "مبلغ", "هزینه", "برای", "را", "رو", "چقدر", "چند", "است", "شود", "کن"}


def normalize_math_text(value: str) -> str:
    text = unicodedata.normalize("NFKC", str(value or "")).translate(_DIGIT_TRANSLATION)
    text = text.translate(str.maketrans({"ي": "ی", "ى": "ی", "ك": "ک", "ة": "ه"}))
    text = text.replace("×", "*").replace("÷", "/").replace("−", "-")
    text = re.sub(r"\bضرب(?:در)?\b", "*", text)
    text = re.sub(r"\bتقسیم\s+بر\b", "/", text)
    text = re.sub(r"\bبه\s+علاوه\b|\bجمع\b", "+", text)
    text = re.sub(r"\bمنهای\b", "-", text)
    return re.sub(r"\s+", " ", text).strip()


def _clean_variable(value: str) -> str:
    value = normalize_math_text(value)
    value = re.sub(r"[^\wآ-ی\s]", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def parse_math_template_definition(message: str) -> dict[str, Any] | None:
    text = normalize_math_text(message)
    if not re.search(r"(?:فرمول|الگوی\s+محاسبه|محاسبه\s+پذیر)", text):
        return None
    unit_match = re.search(r"(?:واحد|خروجی)\s*[:：=]\s*([^\n؛;]{1,40})", text)
    unit = _clean_variable(unit_match.group(1))[:40] if unit_match else ""
    formula_line = text.splitlines()[0].strip()
    formula_line = re.sub(r"(?:واحد|خروجی)\s*[:：=].*$", "", formula_line).strip()
    prefix_match = re.match(r"\s*(?:فرمول|الگوی\s+محاسبه)\s+(.+?)\s*[:：=]\s*(.+)$", formula_line)
    if not prefix_match:
        return None
    name = _clean_variable(prefix_match.group(1))[:120]
    expression_text = prefix_match.group(2).strip()
    variables = [_clean_variable(item) for item in re.findall(r"\{([^{}]{1,80})\}", expression_text)]
    if not variables:
        operands = [
            _clean_variable(part)
            for part in re.split(r"\s*(?:\*|/|\+|-)\s*", expression_text)
            if _clean_variable(part)
        ]
        if len(operands) < 2 or any(re.fullmatch(r"[-+]?\d+(?:\.\d+)?", value) for value in operands):
            return None
        variables = operands
        rebuilt = expression_text
        for variable in sorted(set(variables), key=len, reverse=True):
            rebuilt = re.sub(re.escape(variable), "{" + variable + "}", rebuilt, count=1)
        expression_text = rebuilt
    ordered_variables: list[str] = []
    for variable in variables:
        if variable and variable not in ordered_variables:
            ordered_variables.append(variable)
    if len(ordered_variables) < 1 or len(ordered_variables) > 8:
        return None
    compiled = expression_text
    for index, variable in enumerate(ordered_variables):
        compiled = compiled.replace("{" + variable + "}", f"v{index}")
    compiled = re.sub(r"\s+", "", compiled)
    if not re.fullmatch(r"[v0-9+\-*/().%]+", compiled):
        return None
    return {
        "name": name or "محاسبه آموزشی",
        "variables": ordered_variables,
        "expression": compiled,
        "display_expression": expression_text,
        "unit": unit,
    }


def _decimal_eval(node: ast.AST, values: dict[str, Decimal]) -> Decimal:
    if isinstance(node, ast.Expression):
        return _decimal_eval(node.body, values)
    if isinstance(node, ast.Name) and node.id in values:
        return values[node.id]
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return Decimal(str(node.value))
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
        value = _decimal_eval(node.operand, values)
        return value if isinstance(node.op, ast.UAdd) else -value
    if isinstance(node, ast.BinOp):
        left, right = _decimal_eval(node.left, values), _decimal_eval(node.right, values)
        if isinstance(node.op, ast.Add):
            return left + right
        if isinstance(node.op, ast.Sub):
            return left - right
        if isinstance(node.op, ast.Mult):
            return left * right
        if isinstance(node.op, ast.Div):
            if right == 0:
                raise ZeroDivisionError("تقسیم بر صفر مجاز نیست.")
            return left / right
        if isinstance(node.op, ast.Mod):
            if right == 0:
                raise ZeroDivisionError("باقی‌مانده تقسیم بر صفر مجاز نیست.")
            return left % right
    raise ValueError("فرمول آموزشی نامعتبر است.")


def _format_decimal(value: Decimal) -> str:
    if value == value.to_integral_value():
        return f"{int(value):,}"
    return format(value.normalize(), "f").rstrip("0").rstrip(".")


def _number_value(number: str, scale: str = "") -> Decimal:
    normalized = number.replace(",", "").replace("٬", "")
    return Decimal(normalized) * _SCALES.get(scale.strip(), Decimal(1))


def _variable_aliases(variable: str) -> list[str]:
    normalized = _clean_variable(variable)
    aliases = [normalized]
    stripped = re.sub(r"^(?:تعداد|مبلغ|هزینه|نرخ|مدت|وزن|فاصله)\s+", "", normalized).strip()
    if len(stripped) >= 2:
        aliases.append(stripped)
    if "تعداد روز" in normalized:
        aliases.extend(["روز", "روزها", "مدت توقف"])
    if "نرخ روزانه" in normalized:
        aliases.extend(["مبلغ روزانه", "هزینه روزانه", "نرخ هر روز"])
    result: list[str] = []
    for alias in aliases:
        if alias and alias not in result:
            result.append(alias)
    return result


def _extract_numbers(question: str) -> list[tuple[Decimal, int, int]]:
    pattern = re.compile(r"(?<![\w.])([-+]?\d+(?:[.,]\d+)?)\s*(هزار|میلیون|میلیارد)?")
    values = []
    for match in pattern.finditer(question):
        values.append((_number_value(match.group(1), match.group(2) or ""), match.start(), match.end()))
    return values


def _template_score(question: str, template: dict[str, Any]) -> float:
    query_tokens = {token for token in _clean_variable(question).split() if len(token) >= 2 and token not in _STOPWORDS}
    name_tokens = {token for token in _clean_variable(str(template.get("name") or "")).split() if len(token) >= 2 and token not in _STOPWORDS}
    if not name_tokens or not query_tokens:
        return 0.0
    return len(query_tokens & name_tokens) / len(name_tokens)


def solve_from_templates(question: str, templates: list[dict[str, Any]]) -> dict[str, Any] | None:
    text = normalize_math_text(question)
    numbers = _extract_numbers(text)
    if not numbers:
        return None
    ranked = sorted(templates, key=lambda item: _template_score(text, item), reverse=True)
    for template in ranked:
        score = _template_score(text, template)
        if score < 0.45:
            continue
        raw_variables = template.get("variables")
        if isinstance(raw_variables, str):
            import json

            try:
                raw_variables = json.loads(raw_variables)
            except (TypeError, json.JSONDecodeError):
                raw_variables = []
        variables = [str(value) for value in (raw_variables or [])]
        if not variables or len(numbers) < len(variables):
            continue
        assigned: dict[str, Decimal] = {}
        used_indexes: set[int] = set()
        for index, variable in enumerate(variables):
            best: tuple[int, Decimal] | None = None
            for alias in _variable_aliases(variable):
                for number_index, (value, start, end) in enumerate(numbers):
                    if number_index in used_indexes:
                        continue
                    left = text[max(0, start - 48):start]
                    right = text[end:end + 48]
                    distance = 999
                    left_position = left.rfind(alias)
                    if left_position >= 0:
                        distance = min(distance, len(left) - left_position - len(alias))
                    right_position = right.find(alias)
                    if right_position >= 0:
                        distance = min(distance, right_position)
                    if distance < 999 and (best is None or distance < best[0]):
                        best = (distance, value, number_index)
            if best is not None:
                assigned[f"v{index}"] = best[1]
                used_indexes.add(best[2])
        remaining = [(idx, value) for idx, (value, _start, _end) in enumerate(numbers) if idx not in used_indexes]
        for index in range(len(variables)):
            key = f"v{index}"
            if key not in assigned and remaining:
                number_index, value = remaining.pop(0)
                used_indexes.add(number_index)
                assigned[key] = value
        if len(assigned) != len(variables):
            continue
        expression = str(template.get("expression") or "")
        try:
            result = _decimal_eval(ast.parse(expression, mode="eval"), assigned)
        except (ValueError, SyntaxError, ZeroDivisionError, OverflowError):
            continue
        values = {variables[index]: assigned[f"v{index}"] for index in range(len(variables))}
        return {
            "template_id": template.get("id"),
            "name": str(template.get("name") or "محاسبه آموزشی"),
            "unit": str(template.get("unit") or ""),
            "result": result,
            "formatted_result": _format_decimal(result),
            "values": values,
            "confidence": round(min(1.0, 0.72 + score * 0.28), 4),
        }
    return None
