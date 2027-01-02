// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Where a rule came from, strongest first.</summary>
    public enum SignaturePolicySource
    {
        /// <summary>Cloud Policy (<c>HKCU\Software\Policies\Microsoft\Cloud\Office\16.0</c>), which overrides Group Policy.</summary>
        CloudPolicy,

        /// <summary>Group Policy (<c>HKCU\Software\Policies\Microsoft\Office\16.0</c>).</summary>
        GroupPolicy,

        /// <summary>
        /// A deployed preference (<c>HKCU\Software\Microsoft\Office\16.0\Common\MailSettings</c>). It is no policy, but Outlook's
        /// own Signatures dialog treats it as one (<see cref="SignaturePolicy.LocksSignatures"/>).
        /// </summary>
        Preference,
    }

    /// <summary>
    /// The administrator's signature rules in the registry.
    /// <list type="bullet">
    /// <item><c>DisableSignatures</c> (DWORD 1, the Group Policy "Do not allow signatures for e-mail messages"): no
    /// signature at all.</item>
    /// <item><c>NewSignature</c> / <c>ReplySignature</c> (a string, a signature's name): the default an administrator names
    /// for new mail and for replies and forwards, in a policy or in the preference key. Under either of them
    /// manage_signature writes nothing (<see cref="LocksSignatures"/>).</item>
    /// </list>
    /// Cloud Policy goes before Group Policy, and that before the preference.
    /// <para>
    /// A default that an administrator names does not decide which signature a draft gets. Outlook (Office LTSC 2024) puts the
    /// account's own default in a new mail, a reply and a forward, nothing when the account has none, and keeps its Signature
    /// button open. But its Signatures dialog, once opened under such a setting, rewrites every account's own defaults to the
    /// setting's, and OutlookAI, which reads the account's own, then follows.
    /// </para>
    /// </summary>
    public sealed class SignaturePolicy
    {
        public const string DisableSignaturesValueName = "DisableSignatures";

        public const string NewSignatureValueName = "NewSignature";

        public const string ReplySignatureValueName = "ReplySignature";

        /// <summary>No policy and no preference.</summary>
        public static readonly SignaturePolicy None = new SignaturePolicy(false, null, null, null, null, null);

        public SignaturePolicy(
            bool signaturesDisabled,
            SignaturePolicySource? disabledBy,
            string? newMessage,
            SignaturePolicySource? newMessageSource,
            string? replyForward,
            SignaturePolicySource? replyForwardSource)
        {
            SignaturesDisabled = signaturesDisabled;
            DisabledBy = disabledBy;
            NewMessage = newMessage;
            NewMessageSource = newMessageSource;
            ReplyForward = replyForward;
            ReplyForwardSource = replyForwardSource;
        }

        public bool SignaturesDisabled { get; }

        public SignaturePolicySource? DisabledBy { get; }

        /// <summary>The default for new mail that a policy or the preference names, for every account.</summary>
        public string? NewMessage { get; }

        public SignaturePolicySource? NewMessageSource { get; }

        /// <summary>The same for replies and forwards.</summary>
        public string? ReplyForward { get; }

        public SignaturePolicySource? ReplyForwardSource { get; }

        public string? DefaultFor(bool replyOrForward) => replyOrForward ? ReplyForward : NewMessage;

        public SignaturePolicySource? SourceFor(bool replyOrForward) => replyOrForward ? ReplyForwardSource : NewMessageSource;

        /// <summary>
        /// Whether an administrator names a default signature, for new mail, for replies and forwards or for both. Then
        /// manage_signature creates, changes, renames and deletes no signature, and sets or clears no default, as Outlook's own
        /// Signatures dialog allows nothing of it: that shuts its boxes, its list and its buttons (Office LTSC 2024, seen with both
        /// scopes named; one scope is taken to do the same). It limits what is stored, never one message: a draft may still get
        /// another signature, or none, as Outlook's compose window allows.
        /// </summary>
        public bool LocksSignatures => NewMessage != null || ReplyForward != null;

        /// <summary>
        /// The defaults a setting names, in words, for answers and refusals - "Group Policy names the default signature
        /// 'Corporate' for new messages and 'Corporate reply' for replies and forwards". Null when it names none.
        /// </summary>
        public string? DescribeNamedDefaults()
        {
            string? Named(bool reply) => DefaultFor(reply) == null
                ? null
                : "'" + DefaultFor(reply) + "' for " + (reply ? "replies and forwards" : "new messages");

            string? forNew = Named(false);
            string? forReply = Named(true);
            if (forNew == null || forReply == null)
            {
                string? only = forNew ?? forReply;
                return only == null ? null : Describe(SourceFor(forNew == null)) + " names the default signature " + only;
            }

            return SourceFor(false) == SourceFor(true)
                ? Describe(SourceFor(false)) + " names the default signature " + forNew + " and " + forReply
                : Describe(SourceFor(false)) + " names the default signature " + forNew + ", and " + Describe(SourceFor(true))
                    + " " + forReply;
        }

        public static string Describe(SignaturePolicySource? source)
        {
            switch (source)
            {
                case SignaturePolicySource.CloudPolicy:
                    return "Cloud Policy";
                case SignaturePolicySource.GroupPolicy:
                    return "Group Policy";
                case SignaturePolicySource.Preference:
                    return "a deployed Outlook setting (Common\\MailSettings)";
                default:
                    return "no policy";
            }
        }

        /// <summary>The word for it in the tools' answers.</summary>
        public static string? Token(SignaturePolicySource? source)
        {
            switch (source)
            {
                case SignaturePolicySource.CloudPolicy:
                    return "cloudPolicy";
                case SignaturePolicySource.GroupPolicy:
                    return "groupPolicy";
                case SignaturePolicySource.Preference:
                    return "preference";
                default:
                    return null;
            }
        }

        public static string KeyPath(SignaturePolicySource source)
        {
            var keys = new OfficeSettingKeys(@"Common\MailSettings");
            switch (source)
            {
                case SignaturePolicySource.CloudPolicy:
                    return keys.CloudPolicy;
                case SignaturePolicySource.GroupPolicy:
                    return keys.GroupPolicy;
                default:
                    return keys.User;
            }
        }

        /// <summary>What the settings say. <paramref name="unread"/> gets each key that Windows refuses, which here counts as not set.</summary>
        public static SignaturePolicy Read(IWindowsRegistry registry, ICollection<string>? unread = null)
        {
            SignaturePolicySource[] order = { SignaturePolicySource.CloudPolicy, SignaturePolicySource.GroupPolicy, SignaturePolicySource.Preference };
            bool? disabled = null;
            SignaturePolicySource? disabledBy = null;
            string? newMessage = null;
            SignaturePolicySource? newSource = null;
            string? reply = null;
            SignaturePolicySource? replySource = null;
            foreach (SignaturePolicySource source in order)
            {
                string key = KeyPath(source);

                // Only the two policies have this switch, and the first that has it decides, a zero too.
                if (disabled == null && source != SignaturePolicySource.Preference
                    && registry.TryRead(key, DisableSignaturesValueName, unread) is { } value)
                {
                    disabled = IsOn(value);
                    disabledBy = disabled == true ? source : null;
                }

                if (newMessage == null)
                {
                    newMessage = Name(registry.TryRead(key, NewSignatureValueName, unread));
                    newSource = newMessage != null ? source : null;
                }

                if (reply == null)
                {
                    reply = Name(registry.TryRead(key, ReplySignatureValueName, unread));
                    replySource = reply != null ? source : null;
                }
            }

            return new SignaturePolicy(disabled == true, disabledBy, newMessage, newSource, reply, replySource);
        }

        private static bool IsOn(object value)
        {
            switch (value)
            {
                case int number:
                    return number != 0;
                case long wide:
                    return wide != 0;
                case string text:
                    return int.TryParse(text.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed != 0;
                case byte[] bytes:
                    return bytes.Any(b => b != 0);
                default:
                    return false;
            }
        }

        private static string? Name(object? value)
        {
            string? text = OutlookProfileRegistry.Text(value);
            return string.IsNullOrWhiteSpace(text) ? null : text!.Trim();
        }
    }
}
