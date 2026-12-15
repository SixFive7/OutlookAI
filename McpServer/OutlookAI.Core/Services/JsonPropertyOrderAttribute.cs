#if NETFRAMEWORK
using System;

namespace System.Text.Json.Serialization
{
    /// <summary>
    /// .NET Framework's stand-in for System.Text.Json's <c>JsonPropertyOrderAttribute</c>, so the result models can name
    /// their JSON field order (question 233 (c)) without bringing System.Text.Json into OutlookAI.Core's .NET Framework
    /// build, which the add-in references. Nothing on .NET Framework serializes those models: only the MCP server does,
    /// on .NET, with System.Text.Json's own attribute - this file is compiled for .NET Framework alone. Internal, so no
    /// one outside OutlookAI.Core can mistake it for the real one.
    /// </summary>
    [AttributeUsage(AttributeTargets.Property | AttributeTargets.Field, AllowMultiple = false)]
    internal sealed class JsonPropertyOrderAttribute : Attribute
    {
        /// <summary>Gives the property its position.</summary>
        public JsonPropertyOrderAttribute(int order)
        {
            Order = order;
        }

        /// <summary>The position: lower first.</summary>
        public int Order { get; }
    }
}
#endif
