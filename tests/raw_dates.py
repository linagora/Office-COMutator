"""Donne à un objet COM une date telle que COM la note : des jours depuis le 30 décembre 1899, et l'heure en fraction.

pywin32 l'arrondirait à la milliseconde, et refuserait les dates impossibles. `call` et `Variant` servent aussi à donner
une chaîne nulle, comme Delphi et VB6 : pywin32 en ferait le texte « None ».
"""

import ctypes
from ctypes import POINTER, byref, c_double, c_long, c_short, c_uint, c_ulong, c_ushort, c_void_p

import pythoncom
import winerror
from probe_word import REPLACE_ALL

# Les structures VARIANT, DISPPARAMS et EXCEPINFO de Windows, réduites à ce qui sert ici.


class Value(ctypes.Union):
    _fields_ = [
        *(("date", c_double), ("number", c_long), ("boolean", c_short), ("pointer", c_void_p)),
        ("padding", c_void_p * 2),
    ]


class Variant(ctypes.Structure):
    _anonymous_ = ["value"]
    _fields_ = [("type", c_ushort), ("reserved", c_ushort * 3), ("value", Value)]


class Arguments(ctypes.Structure):
    _fields_ = [("values", POINTER(Variant)), ("numbers", POINTER(c_long)), ("count", c_uint), ("named", c_uint)]


class Failure(ctypes.Structure):
    _fields_ = [
        *(("code", c_ushort), ("reserved", c_ushort), ("texts", c_void_p * 3), ("context", c_ulong)),
        *(("padding", c_void_p * 2), ("scode", c_long)),
    ]


# La septième fonction de l'interface IDispatch.
invoke = ctypes.WINFUNCTYPE(
    *(c_long, c_long, c_void_p, c_uint, c_ushort),
    *(POINTER(Arguments), POINTER(Variant), POINTER(Failure), c_void_p),
)(6, "Invoke")


def call(thing, member, kind, arguments, language):
    """Appelle un membre par son numéro, avec des `Variant` : {numéro de l'argument: valeur}. Rend un booléen, ou None.

    `language` est la langue que l'application cliente annonce : 0 si elle n'en dit rien, comme pywin32.
    """
    # pywin32 ne donne l'adresse de l'objet que dans son affichage : « <PyIDispatch at 0x… with obj at 0x…> ».
    address = c_void_p(int(repr(thing._oleobj_).rpartition("0x")[2].rstrip(">"), 16))
    count = len(arguments)
    given = Arguments((Variant * count)(*arguments.values()), (c_long * count)(*arguments), count, count)
    answer, failure = Variant(), Failure()
    code = invoke(address, member, bytes(16), language, kind, byref(given), byref(answer), byref(failure), None)
    if code:
        details = (0, None, None, None, 0, failure.scode) if code == winerror.DISP_E_EXCEPTION else None
        raise pythoncom.com_error(code, None, details, None)
    return bool(answer.boolean) if answer.type == pythoncom.VT_BOOL else None


def set_date(replacement, days, language=0):
    """Écrit une date dans `Replacement.Text`."""
    number = replacement._oleobj_.GetIDsOfNames(0, "Text")
    date = Variant(type=pythoncom.VT_DATE, date=days)
    call(replacement, number, pythoncom.DISPATCH_PROPERTYPUT, {pythoncom.DISPID_PROPERTYPUT: date}, language)


def replace_with_date(find, days, by_reference=False, language=0):
    """Remplace partout par une date, donnée à `Find.Execute`."""
    member, *numbers = find._oleobj_.GetIDsOfNames(0, "Execute", "ReplaceWith", "Replace")
    place = c_double(days)
    date = Variant(type=pythoncom.VT_DATE, date=days)
    if by_reference:
        date = Variant(type=pythoncom.VT_BYREF | pythoncom.VT_DATE, pointer=ctypes.addressof(place))
    values = date, Variant(type=pythoncom.VT_I4, number=REPLACE_ALL)
    return call(find, member, pythoncom.DISPATCH_METHOD, dict(zip(numbers, values, strict=True)), language)
