// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests;

/// <summary>
/// An <see cref="IOutlookSession"/> that gives every call to one handler, for the tests whose stand-in keeps state of its
/// own. The others put answers in a <see cref="StandInSession"/>. Not sealed, because DispatchProxy derives from it.
/// </summary>
internal class ForwardingSession : DispatchProxy
{
    private Func<MethodInfo, object?[]?, object?> _handle = (member, _) => throw new NotSupportedException(member.Name);
    private bool _defaults;

    /// <summary>
    /// A session whose every call goes to <paramref name="handle"/>, given the member and its arguments. With
    /// <paramref name="defaultsForTheRest"/>, an out argument that the handler left empty and a value it did not give are their
    /// type's default. Without that, an empty one is unboxed on the way back and the call fails for no reason of the test.
    /// </summary>
    internal static IOutlookSession Create(Func<MethodInfo, object?[]?, object?> handle, bool defaultsForTheRest = false)
    {
        object proxy = Create<IOutlookSession, ForwardingSession>()
            ?? throw new InvalidOperationException("DispatchProxy.Create returned null.");
        ((ForwardingSession)proxy)._handle = handle;
        ((ForwardingSession)proxy)._defaults = defaultsForTheRest;
        return (IOutlookSession)proxy;
    }

    /// <inheritdoc />
    protected override object? Invoke(MethodInfo? targetMethod, object?[]? args)
    {
        ArgumentNullException.ThrowIfNull(targetMethod);
        object? handled = _handle(targetMethod, args);
        if (!_defaults)
        {
            return handled;
        }

        ParameterInfo[] parameters = targetMethod.GetParameters();
        for (int i = 0; args != null && i < parameters.Length && i < args.Length; i++)
        {
            if (parameters[i].IsOut && args[i] == null)
            {
                Type slot = parameters[i].ParameterType.GetElementType()!;
                args[i] = slot.IsValueType ? Activator.CreateInstance(slot) : null;
            }
        }

        if (handled != null)
        {
            return handled;
        }

        Type returnType = targetMethod.ReturnType;
        return returnType != typeof(void) && returnType.IsValueType ? Activator.CreateInstance(returnType) : null;
    }
}
