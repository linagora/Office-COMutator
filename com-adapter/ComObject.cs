using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using DISPPARAMS = System.Runtime.InteropServices.ComTypes.DISPPARAMS;
using INVOKEKIND = System.Runtime.InteropServices.ComTypes.INVOKEKIND;

namespace OfficeComutator;

/// <summary>L'interface par laquelle Windows transmet les appels de l'application cliente.</summary>
[ComImport, Guid("00020400-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
interface IDispatch
{
    [PreserveSig]
    int GetTypeInfoCount(out int count);

    [PreserveSig]
    int GetTypeInfo(int index, int locale, out IntPtr typeInfo);

    [PreserveSig]
    int GetIDsOfNames(ref Guid reserved,
        [MarshalAs(UnmanagedType.LPArray, ArraySubType = UnmanagedType.LPWStr, SizeParamIndex = 2)] string[] names,
        int count, int locale, [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 2)] int[] ids);

    [PreserveSig]
    int Invoke(int id, ref Guid reserved, int locale, short kind, ref DISPPARAMS arguments, IntPtr result,
        IntPtr error, IntPtr argumentError);
}

/// <summary>
/// Un objet de Word, tel que le voit l'application cliente. Une interface C# en décrit les membres. La classe en donne
/// les propriétés sous le même nom, et les méthodes avec un seul argument : ceux que l'application cliente a donnés.
/// </summary>
/// <remarks>
/// Il reçoit lui-même les appels, car .NET exécuterait une méthode à sa simple lecture, ne dirait pas quels membres
/// manquent et mettrait toutes les erreurs dans une exception.
/// </remarks>
public abstract class ComObject : LinkedObject, IDispatch, ICustomQueryInterface
{
    const int Ok = 0;
    const int DefaultId = 0;
    const int BadIndex = unchecked((int)0x8002000B);
    const short BooleansAsWords = 2;
    // Un VARIANT : son type, puis sa valeur, qui occupe jusqu'à deux pointeurs.
    const int ValueOffset = 8;
    static readonly int variantSize = ValueOffset + 2 * IntPtr.Size;

    /// <summary>À verrouiller pour chaque appel : l'application cliente peut avoir plusieurs fils.</summary>
    internal static readonly object Turn = new object();

    // Les types de valeurs que Word a reçus pendant les essais. Les dates ont leur propre règle : voir ComDate.
    static readonly VarEnum[] comparedTypes =
    {
        VarEnum.VT_EMPTY, VarEnum.VT_NULL, VarEnum.VT_BOOL, VarEnum.VT_I2, VarEnum.VT_I4, VarEnum.VT_I8, VarEnum.VT_R8,
        VarEnum.VT_BSTR,
    };

    static readonly Dictionary<Type, VarEnum> comTypes = new Dictionary<Type, VarEnum>
    {
        [typeof(bool)] = VarEnum.VT_BOOL,
        [typeof(int)] = VarEnum.VT_I4,
        [typeof(string)] = VarEnum.VT_BSTR,
    };

    readonly Type description;

    protected ComObject(Type description)
    {
        this.description = description;
    }

    /// <summary>Le nom de cet objet dans Word, comme « Document ».</summary>
    protected string ObjectName => description.Name.TrimStart('_');

    IEnumerable<MemberInfo> Members =>
        description.GetMembers().Where(member => member.IsDefined(typeof(DispIdAttribute)));

    /// <summary>Le membre visé quand l'application cliente n'en nomme aucun, ou null.</summary>
    MemberInfo Default => Members.FirstOrDefault(member => IdOf(member) == DefaultId);

    /// <summary>Attend la fin de l'appel en cours, avec sa ligne au journal.</summary>
    public static void WaitForCurrentCall()
    {
        lock (Turn)
        {
        }
    }

    static int IdOf(MemberInfo member)
    {
        return member.GetCustomAttribute<DispIdAttribute>().Value;
    }

    protected static bool SameName(string first, string second)
    {
        return first.Equals(second, StringComparison.OrdinalIgnoreCase);
    }

    CustomQueryInterfaceResult ICustomQueryInterface.GetInterface(ref Guid id, out IntPtr pointer)
    {
        // .NET donnerait sinon son propre IDispatch.
        bool asked = id == typeof(IDispatch).GUID;
        pointer = asked
            ? Marshal.GetComInterfaceForObject(this, typeof(IDispatch), CustomQueryInterfaceMode.Ignore) : IntPtr.Zero;
        return asked ? CustomQueryInterfaceResult.Handled : CustomQueryInterfaceResult.NotHandled;
    }

    int IDispatch.GetTypeInfoCount(out int count)
    {
        count = 1;
        return Ok;
    }

    int IDispatch.GetTypeInfo(int index, int locale, out IntPtr typeInfo)
    {
        ClientLinks.WatchCaller();
        typeInfo = index == 0 ? Marshal.GetITypeInfoForType(description) : IntPtr.Zero;
        return index == 0 ? Ok : BadIndex;
    }

    int IDispatch.GetIDsOfNames(ref Guid reserved, string[] names, int count, int locale, int[] ids)
    {
        ClientLinks.WatchCaller();
        // Le nom du membre, puis ceux des arguments nommés. -1 : inconnu.
        MemberInfo member = Members.FirstOrDefault(one => SameName(one.Name, names[0]));
        ParameterInfo[] parameters = (member as MethodInfo)?.GetParameters() ?? new ParameterInfo[0];
        for (int i = 0; i < count; i++)
        {
            ids[i] = i > 0 ? Array.FindIndex(parameters, one => SameName(one.Name, names[i]))
                : member != null ? IdOf(member) : -1;
        }
        int unknown = Array.IndexOf(ids, -1);
        if (unknown < 0)
        {
            return Ok;
        }
        var failure = new WordError(0x80020006,
            unknown > 0 ? "Argument inconnu : " + names[unknown] + "." : "Membre inconnu.");
        Journal.Write(ObjectName, names[0], failure);
        return failure.HResult;
    }

    int IDispatch.Invoke(int id, ref Guid reserved, int locale, short kind, ref DISPPARAMS arguments, IntPtr result,
        IntPtr error, IntPtr argumentError)
    {
        ClientLinks.WatchCaller();
        MemberInfo member = Members.FirstOrDefault(one => IdOf(one) == id);
        DISPPARAMS received = arguments;
        var asked = (INVOKEKIND)kind;
        if (id == DefaultId && asked == INVOKEKIND.INVOKE_PROPERTYGET)
        {
            // GetTypeInfo décrit le membre par défaut comme une propriété, même si c'est une méthode.
            asked |= INVOKEKIND.INVOKE_FUNC;
        }
        lock (Turn)
        {
            try
            {
                object answer = Journal.Record(
                    ObjectName, member?.Name ?? "numéro " + id, () => Perform(member, asked, received));
                if (answer is ComObject)
                {
                    // Sinon, .NET n'annonce qu'un objet COM quelconque, que VBScript ne sait pas piloter.
                    answer = new DispatchWrapper(answer);
                }
                else if (answer is LinkedObject)
                {
                    // Un parcours : comme dans Word, ce n'est pas un objet qu'on pilote.
                    answer = new UnknownWrapper(answer);
                }
                if (answer != null && result != IntPtr.Zero)
                {
                    Marshal.GetNativeVariantForObject(answer, result);
                }
                return Ok;
            }
            catch (WordError failure)
            {
                if (failure.Code == WordError.Gone)
                {
                    Program.Ended.Set();
                }
                return failure.Report(error);
            }
        }
    }

    /// <summary>Exécute un appel. VBScript demande à la fois une méthode et la lecture d'une propriété.</summary>
    object Perform(MemberInfo member, INVOKEKIND kind, DISPPARAMS arguments)
    {
        Program.CheckNotEnded();
        CheckAlive();
        bool asMethod = kind.HasFlag(INVOKEKIND.INVOKE_FUNC), asRead = kind.HasFlag(INVOKEKIND.INVOKE_PROPERTYGET);
        if (asMethod && member?.GetCustomAttribute<RefusedAttribute>() is RefusedAttribute refused)
        {
            // Avant de lire les arguments, dont le type pourrait donner une autre erreur.
            throw new WordError(WordError.Refused, refused.Reason);
        }
        object[] values = ReadValues(arguments);
        switch (member)
        {
            case MethodInfo method when asMethod:
                return Run(GetType().GetMethod(method.Name), NameArguments(method, values, arguments));
            case MethodInfo when asRead:
                throw new WordError(0x800A16E6, member.Name + " n'est pas une propriété.");
            case PropertyInfo when asRead && values.Length == 0:
                return Read(member.Name);
            case PropertyInfo when asRead:
                // « Documents(1) » en un seul appel : l'argument est pour le membre par défaut de l'objet lu.
                return Read(member.Name) is ComObject { Default: MemberInfo inner } owner
                    ? owner.Perform(inner, kind, arguments)
                    : throw new WordError(0x80020011, member.Name + " se lit sans argument.");
            case PropertyInfo when asMethod:
                throw new WordError(0x800A16E7, member.Name + " n'est pas une méthode.");
            case PropertyInfo { CanWrite: true }:
                Write(member.Name, ComDate.Check(member, values.Single()));
                return null;
            default:
                throw new WordError(0x80020003, "Numéro inconnu, ou propriété en lecture seule.");
        }
    }

    /// <summary>Lève l'erreur de Word si l'application cliente a gardé cet objet trop longtemps.</summary>
    protected virtual void CheckAlive()
    {
    }

    internal object Read(string property)
    {
        return Run(GetType().GetProperty(property).GetGetMethod());
    }

    /// <summary>Écrit une propriété, avec une valeur qui vient d'elle ou d'un argument sans type imposé.</summary>
    internal void Write(string property, object value, bool isTyped = true)
    {
        PropertyInfo target = GetType().GetProperty(property);
        Run(target.GetSetMethod(), ConvertLikeWord(value, target.PropertyType, isTyped));
    }

    object Run(MethodInfo method, params object[] values)
    {
        try
        {
            return method.Invoke(this, values);
        }
        catch (TargetInvocationException exception)
        {
            // L'erreur d'origine, sans perdre l'endroit où elle est née.
            ExceptionDispatchInfo.Capture(exception.InnerException).Throw();
            throw;
        }
    }

    static object[] ReadValues(DISPPARAMS arguments)
    {
        var values = new object[arguments.cArgs];
        for (int i = 0; i < values.Length; i++)
        {
            values[i] = ReadValue(arguments.rgvarg + i * variantSize);
        }
        return values;
    }

    /// <summary>Lit une valeur reçue. Un montant, une liste, un objet ou une erreur est refusé.</summary>
    static object ReadValue(IntPtr variant)
    {
        var type = (VarEnum)Marshal.ReadInt16(variant);
        bool isReference = type.HasFlag(VarEnum.VT_BYREF);
        IntPtr place = isReference ? Marshal.ReadIntPtr(variant, ValueOffset) : variant + ValueOffset;
        type &= ~VarEnum.VT_BYREF;
        switch (type)
        {
            case VarEnum.VT_VARIANT when isReference:
                return ReadValue(place);
            case VarEnum.VT_DATE:
                return new ComDate(BitConverter.Int64BitsToDouble(Marshal.ReadInt64(place)));
            case VarEnum.VT_BSTR when Marshal.ReadIntPtr(place) == IntPtr.Zero:
                // Delphi et VB6 donnent ainsi un texte vide.
                return "";
        }
        object value = Marshal.GetObjectForNativeVariant(variant);
        // .NET fait un nombre de l'erreur d'une cellule Excel : seul le type la distingue.
        return value == Type.Missing || comparedTypes.Contains(type)
            ? value : throw new WordError(WordError.Refused, "Type jamais comparé à Word : " + type + ".");
    }

    /// <summary>
    /// Donne leur nom aux arguments reçus, et convertit ceux qui ont un type imposé. Un argument omis n'y figure pas.
    /// </summary>
    static Dictionary<string, object> NameArguments(MethodInfo method, object[] values, DISPPARAMS arguments)
    {
        ParameterInfo[] parameters = method.GetParameters();
        if (values.Length > parameters.Length)
        {
            throw new WordError(0x8002000E, "Argument de trop.");
        }
        var named = new Dictionary<string, object>();
        for (int i = 0; i < values.Length; i++)
        {
            // Windows donne d'abord les arguments nommés, puis les autres, du dernier au premier.
            ParameterInfo parameter = parameters[i < arguments.cNamedArgs
                ? Marshal.ReadInt32(arguments.rgdispidNamedArgs, i * sizeof(int)) : values.Length - 1 - i];
            if (parameter.IsDefined(typeof(TextOnlyAttribute)) && values[i] is not (string or Missing))
            {
                throw new WordError(0x80020005, parameter.Name + " n'accepte qu'un texte.");
            }
            object value = ComDate.Check(parameter, values[i]);
            if (value != Type.Missing || (IsTyped(parameter) && !parameter.IsOptional))
            {
                named[parameter.Name] = IsTyped(parameter)
                    ? ConvertLikeWord(value, parameter.ParameterType, isTyped: true) : value;
            }
        }
        ParameterInfo missing = parameters.FirstOrDefault(one => !one.IsOptional && !named.ContainsKey(one.Name));
        if (missing != null)
        {
            throw new WordError(
                IsTyped(missing) ? 0x8002000E : 0x8002000F, "Argument obligatoire absent : " + missing.Name + ".");
        }
        return named;
    }

    /// <summary>Dit si Word impose le type d'un argument, au lieu d'en recevoir la valeur telle quelle.</summary>
    static bool IsTyped(ParameterInfo parameter)
    {
        return !parameter.ParameterType.IsByRef;
    }

    /// <summary>
    /// Convertit une valeur. Là où le type est imposé, dans une propriété surtout, Word fait de True le texte « True »
    /// et rend une erreur directe. Ailleurs, il en fait « -1 », et met l'erreur dans une exception.
    /// </summary>
    protected static object ConvertLikeWord(object value, Type type, bool isTyped)
    {
        if (value == Type.Missing)
        {
            throw new WordError(0x8002000F, "Valeur absente.");
        }
        object converted = null;
        int code = value is ComDate date ? date.ToText(out converted) : VariantChangeType(
            ref converted, ref value, isTyped ? BooleansAsWords : (short)0, (short)comTypes[type]);
        return code == Ok ? converted
            : throw new WordError(unchecked((uint)code), "Valeur impossible à convertir.") { Direct = isTyped };
    }

    [DllImport("oleaut32.dll")]
    static extern int VariantChangeType([MarshalAs(UnmanagedType.Struct)] ref object converted,
        [MarshalAs(UnmanagedType.Struct)] ref object value, short flags, short type);
}

/// <summary>Un argument où Word n'accepte qu'un texte : ni un nombre ni une date n'y est converti.</summary>
[AttributeUsage(AttributeTargets.Parameter)]
sealed class TextOnlyAttribute : Attribute
{
}
