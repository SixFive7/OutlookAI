namespace OutlookAI.Core.Com
{
    /// <summary>A failure that says after how long the same call is worth trying again.</summary>
    public interface IRetryAfter
    {
        /// <summary>That many seconds.</summary>
        int RetryAfterSeconds { get; }
    }
}
