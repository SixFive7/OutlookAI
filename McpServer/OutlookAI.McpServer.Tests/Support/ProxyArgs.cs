// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;

namespace OutlookAI.McpServer.Tests;

/// <summary>The arguments a <see cref="DispatchProxy"/> stand-in for <c>IOutlookSession</c> receives.</summary>
internal static class ProxyArgs
{
    /// <summary>
    /// The argument for the parameter named <paramref name="name"/>. By its name, because by its place it would quietly become
    /// another one when the method gets a parameter more.
    /// </summary>
    public static object? Of(MethodInfo method, object?[]? args, string name)
    {
        ParameterInfo[] parameters = method.GetParameters();
        for (int i = 0; args != null && i < parameters.Length && i < args.Length; i++)
        {
            if (string.Equals(parameters[i].Name, name, StringComparison.Ordinal))
            {
                return args[i];
            }
        }

        throw new InvalidOperationException(method.Name + " has no parameter named '" + name + "'.");
    }

    /// <summary>Sets the out parameter named <paramref name="name"/>, where <paramref name="method"/> has one.</summary>
    public static void SetOut(MethodInfo method, object?[]? args, string name, object? value)
    {
        ParameterInfo[] parameters = method.GetParameters();
        for (int i = 0; args != null && i < parameters.Length && i < args.Length; i++)
        {
            if (parameters[i].IsOut && string.Equals(parameters[i].Name, name, StringComparison.Ordinal))
            {
                args[i] = value;
            }
        }
    }
}
