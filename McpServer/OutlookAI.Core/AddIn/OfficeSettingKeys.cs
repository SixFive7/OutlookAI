using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The three registry keys that can hold one group of Outlook's or Office's settings, and the order in which they
    /// decide: Microsoft 365 Cloud Policy, then Group Policy, then the user's own. Outlook takes a value from the first
    /// that holds it: "Read the policy value first, and then if not found, read the preference. (Policy always takes
    /// priority)" (bb742499), and Cloud Policy takes precedence over Group Policy (the Cloud Policy overview). OutlookAI
    /// writes the user's own and reads the other two.
    /// <para>
    /// NOT MEASURED: that Outlook reads a cloud policy for every setting OutlookAI goes by. Where it does not, a value there
    /// would be reported as the organization's while Outlook goes by another.
    /// </para>
    /// </summary>
    public sealed class OfficeSettingKeys
    {
        private const string PoliciesRoot = @"Software\Policies\Microsoft\";

        /// <summary>The keys of a group, named below the Office version: <c>Outlook\Search</c>, <c>Common\MailSettings</c>.</summary>
        public OfficeSettingKeys(string officeVersion, string group)
        {
            if (officeVersion == null)
            {
                throw new ArgumentNullException(nameof(officeVersion));
            }

            string below = officeVersion + @"\" + (group ?? throw new ArgumentNullException(nameof(group)));
            CloudPolicy = PoliciesRoot + @"Cloud\Office\" + below;
            GroupPolicy = PoliciesRoot + @"Office\" + below;
            User = OfficeVersions.OfficeRootKeyPath + below;
            Policies = Array.AsReadOnly(new[] { CloudPolicy, GroupPolicy });
            InOrder = Array.AsReadOnly(new[] { CloudPolicy, GroupPolicy, User });
        }

        /// <summary>
        /// Outlook's search settings: the add-in writes <c>DisableServerAssistedSearch</c> here and the server reports it as
        /// <c>uiSearchBackend</c>, which tells an agent whether the user's search box looks at the mail the agent searched.
        /// </summary>
        public static OfficeSettingKeys OutlookSearch(string officeVersion) => new OfficeSettingKeys(officeVersion, @"Outlook\Search");

        /// <summary>Microsoft 365 Cloud Policy's key, relative to HKEY_CURRENT_USER like the others. Never written.</summary>
        public string CloudPolicy { get; }

        /// <summary>Group Policy's key. Never written, but for the removal of what an earlier OutlookAI left there (<see cref="EarlierPolicyRemoval"/>).</summary>
        public string GroupPolicy { get; }

        /// <summary>The user's own key.</summary>
        public string User { get; }

        /// <summary>The two policy keys, the stronger first.</summary>
        public IReadOnlyList<string> Policies { get; }

        /// <summary>All three, the strongest first.</summary>
        public IReadOnlyList<string> InOrder { get; }

        /// <summary>The value Outlook goes by: the first of the three keys that holds a number under this name; null when none does.</summary>
        public int? Effective(Func<string, string, int?> read, string valueName) => First(InOrder, read, valueName);

        /// <summary>The value a policy sets; null when none does.</summary>
        public int? ByPolicy(Func<string, string, int?> read, string valueName) => First(Policies, read, valueName);

        private static int? First(IReadOnlyList<string> keyPaths, Func<string, string, int?> read, string valueName)
        {
            foreach (string keyPath in keyPaths)
            {
                int? value = read(keyPath, valueName);
                if (value.HasValue)
                {
                    return value;
                }
            }

            return null;
        }
    }
}
