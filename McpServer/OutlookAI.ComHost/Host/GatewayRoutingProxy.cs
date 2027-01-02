// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.ExceptionServices;
using OutlookAI.Core.Com;

namespace OutlookAI.ComHost.Host
{
    /// <summary>
    /// Turns every <see cref="IOutlookSession"/> call in the COM host into one <c>ComGateway.Run</c>.
    /// <para>
    /// It goes through the gateway for the recovery there: a session is built again once when Outlook went away under it.
    /// Which call may then run again is decided here, per operation: a read may, a change may not
    /// (<see cref="ComSessionOperations"/>).
    /// </para>
    /// </summary>
    public class GatewayRoutingProxy : DispatchProxy
    {
        private IComGateway _gateway = null!;

        /// <summary>Creates a proxy routing <see cref="IOutlookSession"/> calls through <paramref name="gateway"/>.</summary>
        public static IOutlookSession Create(IComGateway gateway)
        {
            ArgumentNullException.ThrowIfNull(gateway);

            object proxy = Create<IOutlookSession, GatewayRoutingProxy>()
                ?? throw new InvalidOperationException("DispatchProxy.Create returned null.");
            ((GatewayRoutingProxy)proxy)._gateway = gateway;
            return (IOutlookSession)proxy;
        }

        /// <inheritdoc />
        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args)
        {
            if (targetMethod == null)
            {
                throw new ArgumentNullException(nameof(targetMethod));
            }

            // Test seam: does nothing unless OUTLOOKAI_COMHOST_FAULT names a session fault.
            if (ComHostFaultInjection.TrySessionFault(targetMethod.Name, out IOutlookSession? faulted))
            {
                return InvokeSession(targetMethod, faulted!, args);
            }

            // The one place that may ask for the second run, because the lambda is exactly one contract call and its name
            // is known. RPC_S_CALL_FAILED is among the disconnects and means that the call may have run already:
            // TrySendDraft run again would send a second mail, past the approval that the server checked.
            ComSessionRecovery recovery = !ComSessionOperations.IsRetryable(targetMethod.Name)
                ? ComSessionRecovery.None
                : ComSessionOperations.NeverStartsOutlook(targetMethod.Name) ? ComSessionRecovery.WhileOutlookRuns : ComSessionRecovery.RebuildOnce;

            return _gateway.Run<object?>(session => InvokeSession(targetMethod, session, args), recovery);
        }

        /// <summary>
        /// Calls one contract method on the session and throws what the session threw, without the
        /// <see cref="TargetInvocationException"/> around it: <c>ComGateway.Run</c> looks at the type to see a disconnect,
        /// and the message of the wrapper says nothing. <see cref="ExceptionDispatchInfo"/> keeps the stack inside the
        /// session.
        /// </summary>
        private static object? InvokeSession(MethodInfo targetMethod, IOutlookSession session, object?[]? args)
        {
            try
            {
                return targetMethod.Invoke(session, args);
            }
            catch (TargetInvocationException ex) when (ex.InnerException != null)
            {
                ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
                throw; // Unreachable - Throw() does not return, but the compiler cannot know.
            }
        }
    }
}
