// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics.CodeAnalysis;
using System.Net;
using System.Net.Http;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The client with which OutlookAI asks for its updates and for the mail server's .NET runtime.</summary>
    public static class InternetClient
    {
        /// <summary>
        /// A client that signs in, as the Windows user, to the proxy that Windows is set to use, as a browser does. Without that, a
        /// proxy of a company that asks who it is refuses every request. It has no time limit, because the one of an
        /// <see cref="HttpClient"/> does not cover a body that is read after the headers came: every request needs its own.
        /// </summary>
        [SuppressMessage("Security", "CA5399:HttpClient is created without enabling CheckCertificateRevocationList",
            Justification = "A company's proxy that reads the traffic makes certificates that name no list of revoked ones, and PCs behind it would get no update any more. What arrives is checked itself: an installer by its pinned signature, and the runtime by its pinned SHA-512.")]
        public static HttpClient Create()
        {
            return new HttpClient(new HttpClientHandler { DefaultProxyCredentials = CredentialCache.DefaultCredentials })
            {
                Timeout = Timeout.InfiniteTimeSpan
            };
        }
    }
}
