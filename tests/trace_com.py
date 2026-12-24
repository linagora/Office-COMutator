"""Exécute une application cliente écrite avec pywin32, sans la modifier, et note ses appels COM.

Usage : python trace_com.py JOURNAL.jsonl CLIENT.py ARGUMENTS...
Ni chemin ni valeur dans le journal : une chaîne y est notée « str ». La durée des appels, qui change à chaque fois, va
dans un autre fichier du même dossier, durees.jsonl.
Si START_SIGNAL nomme un fichier, l'application l'attend dès qu'elle a son objet `Application`. Elle dit qu'elle est
prête par un fichier .pret, dans le même dossier.
"""

import json
import os
import runpy
import sys
import time
from itertools import takewhile
from pathlib import Path

import pythoncom
import win32com.client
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
    """Relais vers un objet COM : mêmes appels, notés et chronométrés au passage."""

    def __init__(self, target, log, timed):
        self.target, self.log, self.timed = target, log, timed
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
            "omitted": names[len(sent) :],
            **types,
        }
        try:
            result = self.timed(member, invoke)
        except pythoncom.com_error as error:
            self.log(entry | {"hresult": f"0x{error.hresult & 0xFFFFFFFF:08X}"})
            raise
        self.log(entry | {"result": value_name(result)})
        return result


def wait_for_start():
    """Attend le signal du départ, si d'autres applications clientes ont été lancées en même temps."""
    if signal := os.environ.get("START_SIGNAL"):
        Path(signal).with_name(f"{os.getpid()}.pret").touch()
        while not Path(signal).exists():
            time.sleep(0.01)


def main(journal, client, *args):
    durations = Path(journal).with_name("durees.jsonl")
    with open(journal, "w", encoding="utf-8") as calls_file, open(durations, "w", encoding="utf-8") as durations_file:

        def log(entry):
            print(json.dumps(entry, ensure_ascii=False), file=calls_file)

        def timed(member, call):
            start = time.perf_counter()
            try:
                return call()
            finally:
                seconds = time.perf_counter() - start
                entry = {"member": member, "start": round(start, 4), "seconds": round(seconds, 4)}
                print(json.dumps(entry), file=durations_file)

        original_create, original_init = win32com.client.Dispatch, dynamic.CDispatch.__init__

        def timed_create(*names, **options):
            application = timed("Dispatch", lambda: original_create(*names, **options))
            wait_for_start()
            return application

        def traced_init(self, target, *rest, **options):
            original_init(self, TracedDispatch(target, log, timed), *rest, **options)

        win32com.client.Dispatch, dynamic.CDispatch.__init__ = timed_create, traced_init
        sys.argv = [client, *args]
        runpy.run_path(client, run_name="__main__")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
