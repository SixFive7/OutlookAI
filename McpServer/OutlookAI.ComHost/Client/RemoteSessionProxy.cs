// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.Versioning;
using System.Text.Json;
using OutlookAI.ComHost.Protocol;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Client
{
    /// <summary>
    /// The server's <see cref="IOutlookSession"/>: every call becomes one round trip to the COM host, with a deadline.
    /// <para>
    /// A <see cref="DispatchProxy"/>, and the child dispatches by reflection over the same interface, so a method added to
    /// <see cref="IOutlookSession"/> works on both sides without a hand-written pair.
    /// </para>
    /// <para>
    /// The call blocks the calling thread. That is safe because the supervisor ends the wait at the deadline by ending the
    /// child.
    /// </para>
    /// </summary>
    [SupportedOSPlatform("windows")]
    public class RemoteSessionProxy : DispatchProxy
    {
        private ComHostSupervisor _supervisor = null!;

        /// <summary>Creates a session proxy bound to <paramref name="supervisor"/>.</summary>
        internal static IOutlookSession Create(ComHostSupervisor supervisor)
        {
            ArgumentNullException.ThrowIfNull(supervisor);

            object proxy = Create<IOutlookSession, RemoteSessionProxy>()
                ?? throw new InvalidOperationException("DispatchProxy.Create returned null.");
            ((RemoteSessionProxy)proxy)._supervisor = supervisor;
            return (IOutlookSession)proxy;
        }

        /// <inheritdoc />
        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args)
        {
            ArgumentNullException.ThrowIfNull(targetMethod);

            ParameterInfo[] parameters = targetMethod.GetParameters();
            Dictionary<string, object?> arguments = BuildArguments(parameters, args);

            // The table is in Core (ComOperationClasses), where a test can read it.
            ComHostOperationClass operationClass = ComOperationClasses.ClassOf(targetMethod.Name);

            // At most what is left of the enclosing operation's aggregate budget.
            long callDeadline = ComHostPolicy.DeadlineFor(
                operationClass, ComHostRequestContext.DeadlineOverrideMilliseconds);
            long effectiveDeadline = ComHostPolicy.EffectiveDeadlineMilliseconds(
                callDeadline, ComHostRequestContext.RemainingAggregateMilliseconds);
            if (effectiveDeadline <= 0)
            {
                // The aggregate ran out and not this call's own budget, and the message says so.
                throw new TimeoutException(
                    $"The Outlook operation ran out of its overall time budget before '{targetMethod.Name}' could be sent "
                    + "to Outlook - earlier steps of the same call used it up. Ask for less (fewer ids, one folder) and call again.");
            }

            // Before the round trip, because one that fails with a bare COMException names no operation, and the tool layer
            // needs the name to decide whether "call again" is safe advice.
            ComHostRequestContext.NoteOperation(targetMethod.Name);

            // A caller that gave the whole call a limit gets its answer within it: outlook_health. Every other waits for
            // an Outlook that is starting and for its turn. A budget with the connect floor is one for the work alone.
            object? sent = arguments.Count == 0 ? null : arguments;
            bool answersWithinItsLimit = ComHostRequestContext.DeadlineOverrideMilliseconds is > 0 && !ComHostRequestContext.AllowConnectFloor;
            ComHostInvocationResult invocation = (answersWithinItsLimit
                    ? _supervisor.InvokeAsync(
                        targetMethod.Name, sent, operationClass, effectiveDeadline, allowConnectFloor: false, ComHostRequestContext.Token,
                        connectsFirst: true)
                    : _supervisor.InvokeWhenReadyAsync(
                        targetMethod.Name, sent, operationClass, effectiveDeadline, ComHostRequestContext.AllowConnectFloor, ComHostRequestContext.Token))
                .GetAwaiter()
                .GetResult();

            WriteBackOutputs(parameters, args, invocation.Outputs);

            if (targetMethod.ReturnType == typeof(void) || invocation.Result is not JsonElement element)
            {
                return null;
            }

            return element.Deserialize(targetMethod.ReturnType, ComHostProtocol.Json);
        }

        private static Dictionary<string, object?> BuildArguments(ParameterInfo[] parameters, object?[]? args)
        {
            Dictionary<string, object?> arguments = new Dictionary<string, object?>(StringComparer.Ordinal);
            if (args == null)
            {
                return arguments;
            }

            for (int i = 0; i < parameters.Length && i < args.Length; i++)
            {
                ParameterInfo parameter = parameters[i];

                // An out parameter carries no input.
                if (parameter.IsOut)
                {
                    continue;
                }

                arguments[parameter.Name!] = args[i];
            }

            return arguments;
        }

        private static void WriteBackOutputs(
            ParameterInfo[] parameters,
            object?[]? args,
            IReadOnlyDictionary<string, JsonElement>? outputs)
        {
            if (args == null || outputs == null || outputs.Count == 0)
            {
                return;
            }

            for (int i = 0; i < parameters.Length && i < args.Length; i++)
            {
                ParameterInfo parameter = parameters[i];
                if (!parameter.ParameterType.IsByRef)
                {
                    continue;
                }

                if (!outputs.TryGetValue(parameter.Name!, out JsonElement value))
                {
                    continue;
                }

                Type valueType = parameter.ParameterType.GetElementType()!;
                args[i] = value.ValueKind == JsonValueKind.Null
                    ? null
                    : value.Deserialize(valueType, ComHostProtocol.Json);
            }
        }
    }
}
