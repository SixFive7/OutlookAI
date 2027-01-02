// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Which deadline an operation gets. In Core beside <see cref="ComOperationBudgets"/>, where the service layer and the
    /// tests can see it.
    /// </summary>
    public enum ComHostOperationClass
    {
        Operation = 0,

        /// <summary>Connecting to Outlook, which may have to start.</summary>
        Connect = 1,

        /// <summary>
        /// The check of recent mail and <c>thread</c>'s walk. They may take ten minutes on a large mailbox, and <c>read</c>
        /// and <c>move_mail</c> keep the short deadline that finds an Outlook that hangs.
        /// </summary>
        FreshnessSweep = 2,
    }

    /// <summary>
    /// Which class each <see cref="IOutlookSession"/> operation has. A long class is only for work that its caller knows to
    /// be slow. A name that is not in the table gets <see cref="ComHostOperationClass.Operation"/>, the short one. T1
    /// <c>FreshnessSweepClassTests</c> asserts the class of every method of the contract.
    /// </summary>
    public static class ComOperationClasses
    {
        /// <summary>
        /// Both bring the same budget and are judged by the same deadline. In the ordinary class a walk that ran out of it
        /// would count as an Outlook that hangs (<c>ComHostPolicy.TimeoutIndicatesUnresponsiveness</c>).
        /// </summary>
        private static readonly HashSet<string> FreshnessSweepNames = new HashSet<string>(StringComparer.Ordinal)
        {
            nameof(IOutlookSession.SweepFoldersNewerThan),
            nameof(IOutlookSession.TryGetConversationItems),
        };

        /// <summary>For T1.</summary>
        public static IReadOnlyCollection<string> FreshnessSweepOperations => FreshnessSweepNames;

        /// <summary>
        /// The class of <paramref name="operationName"/>; <see cref="ComHostOperationClass.Operation"/> for a name that is
        /// not in the table.
        /// </summary>
        public static ComHostOperationClass ClassOf(string? operationName)
        {
            return operationName != null && FreshnessSweepNames.Contains(operationName)
                ? ComHostOperationClass.FreshnessSweep
                : ComHostOperationClass.Operation;
        }
    }
}
