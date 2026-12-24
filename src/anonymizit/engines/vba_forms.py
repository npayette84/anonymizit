"""Forms, and controls on a sheet, in the macros that use them. Both are gone from the result, and the macros have to start without them."""

from __future__ import annotations

import re

from . import vba
from .vba_code import Statement

Code = list[tuple[vba.Module, list[Statement]]]

def owners(code: Code) -> dict[str, str]:
    """The forms, and the variables that stand for one."""
    forms = {module.name.casefold() for module, _ in code if module.kind == vba.FORM}
    out = {form: form for form in forms}
    for _, statements in code:
        for statement in statements if forms else ():
            spoken = [t.small for t in statement.tokens if t.kind == "word"]
            for i, word in enumerate(spoken):
                if word in forms and i:
                    back = i - 1 if spoken[i - 1] != "new" else i - 2
                    if back >= 1 and spoken[back] == "as":
                        out[spoken[back - 1]] = word
                    elif spoken[0] == "set" and len(spoken) > 2:
                        out[spoken[1]] = word
    return out


def parts(code: Code, owners: dict[str, str]) -> dict[str, str]:
    """What the other macros read from a form: UserForm1.TextBox1, or .TextBox1 below With UserForm1."""
    out: dict[str, str] = {}
    inside: list[bool] = []
    for module, statements in code if owners else ():
        for statement in statements if module.kind != vba.FORM else ():
            shown = [t for t in statement.tokens if t.kind != "space"]
            if statement.first == "with":
                inside.append(len(shown) > 1 and shown[1].small in owners)
            elif statement.first == "end" and "with" in statement.words and inside:
                inside.pop()
            for i, token in enumerate(shown[1:], 1):
                if token.kind != "word" or shown[i - 1].text != ".":
                    continue
                before = shown[i - 2] if i > 1 else None
                of_form = before.small in owners if before is not None and (before.kind == "word" or before.text == ")") else bool(inside and inside[-1])
                if of_form and token.small not in _RESERVED:
                    out.setdefault(token.small, token.text)
    return out


def controls(code: Code) -> dict[str, list[str]]:
    """Buttons and lists of the ActiveX kind on a sheet. The sheet has none any more, but its macros still name them."""
    spoken = {token.small for _, statements in code for statement in statements for token in statement.tokens if token.kind == "word"}
    out: dict[str, list[str]] = {}
    for module, statements in code:
        for statement in statements if module.kind == vba.DOCUMENT else ():
            token = statement.tokens[0] if statement.tokens else None
            found = re.fullmatch(r'\s*Attribute\s+VB_Control\s*=\s*"([^\W\d]\w{0,99}),.*', token.text, re.I | re.S) if token is not None and token.kind == "attribute" else None
            if found and found[1].casefold() in spoken and found[1] not in out.setdefault(module.name, []):
                out[module.name].append(found[1])
    return out


_RESERVED = {"show", "hide", *"print get put let set next end loop open close write input for if else do while wend with sub function property dim const static type case select stop resume return goto on is not and or xor new me true false nothing null empty".split()}


def stand_in(name: str, parts: list[str]) -> str:
    """A class with the name of a form that is gone. Without it, no macro of a module that names the form would start."""
    settings = {"VB_GlobalNameSpace": False, "VB_Creatable": False, "VB_PredeclaredId": True, "VB_Exposed": False, "VB_TemplateDerived": False, "VB_Customizable": False}
    lines = [f'Attribute VB_Name = "{name}"', f'Attribute VB_Base = "{vba.CLASS_BASE}"', *(f"Attribute {key} = {value}" for key, value in settings.items())]
    lines += [f"Public {part} As Variant" for part in parts]
    lines += ["Public Sub Show(Optional ByVal Modal As Variant)", '    MsgBox "This form was taken out of the copy."', "End Sub", "Public Sub Hide()", "End Sub"]
    return "\n".join(lines) + "\n"
