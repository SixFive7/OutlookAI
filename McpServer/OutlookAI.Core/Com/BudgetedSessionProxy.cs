// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Reflection;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// An <see cref="IOutlookSession"/> that starts no further call once the budget of the operation around it is spent:
    /// the half of that budget that a session in this process can hold. A single call cannot be ended here, so an operation
    /// can run over by one call; only the COM host, which can be killed, has a real limit.
    /// <para>
    /// Connecting is not counted: the clock starts when the session is there.
    /// </para>
    /// </summary>
    public class BudgetedSessionProxy : DispatchProxy
    {
        private IOutlookSession _inner = null!;
        private long _startTimestamp;
        private long _budgetMilliseconds;

        /// <summary>
        /// Wraps <paramref name="inner"/> with this budget. Zero or less is no budget, and gives the session itself.
        /// </summary>
        public static IOutlookSession Wrap(IOutlookSession inner, int budgetMilliseconds)
        {
            if (inner == null)
            {
                throw new ArgumentNullException(nameof(inner));
            }

            if (budgetMilliseconds <= 0)
            {
                return inner;
            }

            object proxy = Create<IOutlookSession, BudgetedSessionProxy>()
                ?? throw new InvalidOperationException("DispatchProxy.Create returned null.");
            BudgetedSessionProxy typed = (BudgetedSessionProxy)proxy;
            typed._inner = inner;
            typed._budgetMilliseconds = budgetMilliseconds;
            typed._startTimestamp = Stopwatch.GetTimestamp();
            return (IOutlookSession)proxy;
        }

        /// <summary>What is left of the budget, never below zero.</summary>
        public static long RemainingMilliseconds(long budgetMilliseconds, long elapsedMilliseconds)
        {
            long remaining = budgetMilliseconds - elapsedMilliseconds;
            return remaining > 0 ? remaining : 0;
        }

        /// <summary>Whether a call may still be started.</summary>
        public static bool CanDispatch(long budgetMilliseconds, long elapsedMilliseconds)
        {
            return RemainingMilliseconds(budgetMilliseconds, elapsedMilliseconds) >= ComOperationBudgets.MinimumDispatchDeadlineMs;
        }

        /// <summary>What a caller reads when the budget is spent. Public, so that T1 holds it.</summary>
        public static string BudgetExhaustedMessage(string operation, long budgetMilliseconds)
        {
            return $"This call used up its {ComOperationBudgets.InSeconds(budgetMilliseconds)} before '{operation}' could be started. "
                + "Ask for less (fewer ids, one folder) and call again.";
        }

        /// <inheritdoc />
        protected override object? Invoke(MethodInfo? targetMethod, object?[]? args)
        {
            if (targetMethod == null)
            {
                throw new ArgumentNullException(nameof(targetMethod));
            }

            long elapsed = (long)Stopwatch.GetElapsedTime(_startTimestamp).TotalMilliseconds;
            if (!CanDispatch(_budgetMilliseconds, elapsed))
            {
                throw new TimeoutException(BudgetExhaustedMessage(targetMethod.Name, _budgetMilliseconds));
            }

            // A failure comes as the session threw it: the tool layer and ComGateway go by its type and HRESULT.
            return targetMethod.Invoke(_inner, BindingFlags.DoNotWrapExceptions, null, args, null);
        }
    }
}
