"""Exécute une application cliente écrite avec pywin32, sans la modifier, et note ses appels COM.

Usage : python trace_com.py JOURNAL.jsonl CLIENT.py ARGUMENTS...
Ni chemin ni valeur dans le journal : une chaîne y est notée « str ».
"""

import json
import runpy
import sys
from itertools import takewhile

import pythoncom
from win32com.client import dynamic

KINDS = {
    pythoncom.DISPATCH_METHOD: "méthode",
    pythoncom.DISPATCH_PROPERTYGET: "lecture",
    pythoncom.DISPATCH_PROPERTYPUT: "écriture",
}
BYREF = 0x4000
TYPES = {3: "I4", 8: "BSTR", 9: "DISPATCH", 11: "BOOL", 12: "VARIANT", 24: "VOID"}


def type_name(vt):
    base = TYPES.get(vt & ~BYREF, f"VT_{vt & ~BYREF}")
    return f"{base}*" if vt & BYREF else base


def value_name(value):
    if isinstance(value, str):
        return "str"
    return "IDispatch" if isinstance(value, dynamic.PyIDispatchType) else repr(value)


class TracedDispatch:
    """Relais vers un objet COM : mêmes appels, notés au passage."""

    def __init__(self, target, log):
        self.target, self.log = target, log
        self.typeinfo = target.GetTypeInfo()
        self.name = self.typeinfo.GetDocumentation(-1)[0]

    def __getattr__(self, name):
        return getattr(self.target, name)

    def GetIDsOfNames(self, lcid, name):
        self.log({"object": self.name, "member": name, "kind": "GetIDsOfNames"})
        return self.target.GetIDsOfNames(lcid, name)

    def Invoke(self, dispid, lcid, kind, want_result, *args):
        return self.call(dispid, kind, args, {}, lambda: self.target.Invoke(dispid, lcid, kind, want_result, *args))

    def InvokeTypes(self, dispid, lcid, kind, result_type, arg_types, *args):
        types = {"arg_types": [type_name(item[0]) for item in arg_types], "result_type": type_name(result_type[0])}
        return self.call(
            dispid,
            kind,
            args,
            types,
            lambda: self.target.InvokeTypes(dispid, lcid, kind, result_type, arg_types, *args),
        )

    def call(self, dispid, kind, args, types, invoke):
        member, *names = self.typeinfo.GetNames(dispid)
        # pywin32 n'envoie que les arguments placés avant le premier argument omis.
        sent = list(takewhile(lambda arg: arg is not pythoncom.Missing, args))
        entry = {"object": self.name, "member": member, "dispid": dispid, "kind": KINDS.get(kind, kind)}
        entry |= {
            "args": dict(zip(names or ["value"], map(value_name, sent))),
            "omitted": len(args) - len(sent),
            **types,
        }
        try:
            result = invoke()
        except pythoncom.com_error as error:
            self.log(entry | {"hresult": f"0x{error.hresult & 0xFFFFFFFF:08X}"})
            raise
        self.log(entry | {"result": value_name(result)})
        return result


def main(journal, client, *args):
    with open(journal, "w", encoding="utf-8") as file:

        def log(entry):
            print(json.dumps(entry, ensure_ascii=False), file=file)

        original = dynamic.CDispatch.__init__

        def traced_init(self, target, *rest, **options):
            original(self, TracedDispatch(target, log), *rest, **options)

        dynamic.CDispatch.__init__ = traced_init
        sys.argv = [client, *args]
        runpy.run_path(client, run_name="__main__")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
