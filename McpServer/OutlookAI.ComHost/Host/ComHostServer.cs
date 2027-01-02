// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Host
{
    /// <summary>
    /// The child's side of the pipe: reads requests, runs them on the COM session and writes the answers back.
    /// <para>
    /// Requests are found by reflection over the contract interface that both ends share, so a method added to it can be
    /// called without a second list of names.
    /// </para>
    /// <para>
    /// One request at a time. All Outlook work runs on one STA thread anyway, and it tells the parent something simple and
    /// true: the request that has no answer yet is the one that is stuck.
    /// </para>
    /// </summary>
    internal sealed class ComHostServer
    {
        private readonly Stream _pipe;
        private readonly object _target;
        private readonly Type _contract;
        private readonly SemaphoreSlim _writeLock = new SemaphoreSlim(1, 1);
        private readonly Dictionary<string, MethodInfo> _operations;
        private readonly int _maxFrameBytes;

        /// <param name="pipe">The connected pipe to the parent.</param>
        /// <param name="maxFrameBytes">Test seam: a lower limit than <see cref="ComHostProtocol.MaxFrameBytes"/>.</param>
        /// refusal path below without building a 64 MB answer to provoke it.
        /// </param>
        internal ComHostServer(Stream pipe, object target, Type contract, int maxFrameBytes = ComHostProtocol.MaxFrameBytes)
        {
            _pipe = pipe;
            _target = target;
            _contract = contract;
            _maxFrameBytes = maxFrameBytes;
            _operations = contract
                .GetMethods()
                .GroupBy(m => m.Name, StringComparer.Ordinal)
                .ToDictionary(g => g.Key, g => g.First(), StringComparer.Ordinal);
        }

        /// <summary>Serves until the pipe closes or <paramref name="cancellationToken"/> fires.</summary>
        internal async Task ServeAsync(CancellationToken cancellationToken)
        {
            await SendEventAsync(ComHostEvents.Ready).ConfigureAwait(false);

            while (!cancellationToken.IsCancellationRequested)
            {
                ComHostRequest? request;
                try
                {
                    request = await ComHostProtocol
                        .ReadFrameAsync<ComHostRequest>(_pipe, cancellationToken)
                        .ConfigureAwait(false);
                }
                catch (OperationCanceledException)
                {
                    return;
                }
                catch (IOException)
                {
                    // The parent went away in the middle of a frame.
                    return;
                }

                if (request == null)
                {
                    // The parent closed the pipe. Ending here is what lets the child go in order, with its Outlook objects
                    // released.
                    return;
                }

                ComHostResponse response = Invoke(request);
                try
                {
                    await WriteAsync(response, cancellationToken).ConfigureAwait(false);
                }
                catch (ComHostProtocolException ex)
                {
                    // The answer is too large for a frame. It is answered with a refusal, which always fits: leaving the
                    // loop would end this process, and every later request with it.
                    try
                    {
                        await WriteAsync(TooLarge(request, ex), cancellationToken).ConfigureAwait(false);
                    }
                    catch (IOException)
                    {
                        return;
                    }
                }
                catch (IOException)
                {
                    return;
                }
            }
        }

        /// <summary>
        /// A refusal to frame an answer, as an answer the caller can act on: the operation, the size and the limit, and
        /// whether something was changed. The work itself ran to its end before anything was framed.
        /// </summary>
        private static ComHostResponse TooLarge(ComHostRequest request, ComHostProtocolException refusal)
        {
            return Failure(
                request.Id,
                nameof(ComHostResponseTooLargeException),
                $"The answer to '{request.Operation}' was too large to return in one piece: {refusal.Message} "
                + MutationOutcome.DescribeAnswerLost(request.Operation));
        }

        /// <summary>Sends the parent an event that answers no request, such as Outlook having gone.</summary>
        internal async Task SendEventAsync(string eventName)
        {
            try
            {
                await WriteAsync(
                    new ComHostResponse { Id = 0, Event = eventName, Ok = true },
                    CancellationToken.None).ConfigureAwait(false);
            }
            catch (Exception)
            {
                // An event only saves the parent time; losing one must not end this process.
            }
        }

        private async Task WriteAsync(ComHostResponse response, CancellationToken cancellationToken)
        {
            byte[] frame = ComHostProtocol.EncodeFrame(response, _maxFrameBytes);
            await _writeLock.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                await _pipe.WriteAsync(frame, cancellationToken).ConfigureAwait(false);
                await _pipe.FlushAsync(cancellationToken).ConfigureAwait(false);
            }
            finally
            {
                _ = _writeLock.Release();
            }
        }

        private ComHostResponse Invoke(ComHostRequest request)
        {
            if (!_operations.TryGetValue(request.Operation, out MethodInfo? method))
            {
                return Failure(
                    request.Id,
                    nameof(MissingMethodException),
                    $"Operation '{request.Operation}' is not part of {_contract.Name}.");
            }

            object?[] arguments;
            try
            {
                arguments = BindArguments(method, request.Arguments);
            }
            catch (Exception ex)
            {
                return Failure(request.Id, nameof(ArgumentException), $"Could not bind arguments for '{request.Operation}': {ex.Message}");
            }

            try
            {
                // Test seam: does nothing unless OUTLOOKAI_COMHOST_FAULT is set. Before the call reaches Outlook, so that
                // the deadline, the kill and the new child can be tested without one.
                ComHostFaultInjection.Apply(request.Operation);

                object? result = method.Invoke(_target, arguments);
                JsonElement? encoded = null;
                if (method.ReturnType != typeof(void) && result != null)
                {
                    encoded = JsonSerializer.SerializeToElement(result, method.ReturnType, ComHostProtocol.Json);
                }

                return new ComHostResponse
                {
                    Id = request.Id,
                    Ok = true,
                    Result = encoded,
                    Outputs = CollectOutputs(method, arguments),
                };
            }
            catch (Exception ex)
            {
                return FromException(request.Id, ex);
            }
        }

        private static object?[] BindArguments(MethodInfo method, JsonElement? argumentObject)
        {
            ParameterInfo[] parameters = method.GetParameters();
            if (parameters.Length == 0)
            {
                return Array.Empty<object?>();
            }

            object?[] bound = new object?[parameters.Length];
            for (int i = 0; i < parameters.Length; i++)
            {
                ParameterInfo parameter = parameters[i];
                string name = parameter.Name ?? throw new ArgumentException("Contract parameters must be named.");

                if (argumentObject is { ValueKind: JsonValueKind.Object } obj
                    && obj.TryGetProperty(name, out JsonElement value)
                    && value.ValueKind != JsonValueKind.Undefined)
                {
                    bound[i] = value.Deserialize(parameter.ParameterType, ComHostProtocol.Json);
                    continue;
                }

                bound[i] = parameter.HasDefaultValue
                    ? parameter.DefaultValue
                    : DefaultOf(parameter.ParameterType);
            }

            return bound;
        }

        private static object? DefaultOf(Type type)
        {
            if (type.IsByRef)
            {
                type = type.GetElementType()!;
            }

            return type.IsValueType ? Activator.CreateInstance(type) : null;
        }

        /// <summary>
        /// The values of the by-ref parameters after the call, so that the caller's own <c>out</c> variables can be filled.
        /// </summary>
        private static Dictionary<string, JsonElement>? CollectOutputs(MethodInfo method, object?[] arguments)
        {
            Dictionary<string, JsonElement>? outputs = null;
            ParameterInfo[] parameters = method.GetParameters();
            for (int i = 0; i < parameters.Length; i++)
            {
                ParameterInfo parameter = parameters[i];
                if (!parameter.ParameterType.IsByRef)
                {
                    continue;
                }

                Type valueType = parameter.ParameterType.GetElementType()!;
                outputs ??= new Dictionary<string, JsonElement>(StringComparer.Ordinal);
                outputs[parameter.Name!] = JsonSerializer.SerializeToElement(arguments[i], valueType, ComHostProtocol.Json);
            }

            return outputs;
        }

        private static ComHostResponse FromException(long id, Exception ex)
        {
            Exception actual = Unwrap(ex);
            string? reason = TryReadReason(actual);
            return new ComHostResponse
            {
                Id = id,
                Ok = false,
                Error = new ComHostError
                {
                    Type = actual.GetType().Name,
                    Message = actual.Message,
                    HResult = actual is COMException com ? com.HResult : null,
                    Reason = reason,
                },
            };
        }

        /// <summary>
        /// Takes the reflection wrappers off a failure before it becomes the wire error. Only type, message, HRESULT and
        /// reason cross the pipe, and a <see cref="TargetInvocationException"/> has nothing useful in any of them.
        /// </summary>
        private static Exception Unwrap(Exception ex)
        {
            const int MaxDepth = 8;
            Exception current = ex;
            int depth = 0;
            while (depth++ < MaxDepth && current is TargetInvocationException { InnerException: { } inner })
            {
                current = inner;
            }

            return current;
        }

        /// <summary>
        /// The machine-readable reason that draft and send refusals carry. Read by reflection, so that their types are not
        /// named here.
        /// </summary>
        private static string? TryReadReason(Exception ex)
        {
            PropertyInfo? property = ex.GetType().GetProperty("Reason", BindingFlags.Public | BindingFlags.Instance);
            if (property == null || property.PropertyType != typeof(string))
            {
                return null;
            }

            return property.GetValue(ex) as string;
        }

        private static ComHostResponse Failure(long id, string type, string message)
        {
            return new ComHostResponse
            {
                Id = id,
                Ok = false,
                Error = new ComHostError { Type = type, Message = message },
            };
        }
    }
}
