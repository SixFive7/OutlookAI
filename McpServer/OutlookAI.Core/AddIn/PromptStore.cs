// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The registry operations <see cref="PromptStore"/> needs, apart, so that its rules can be tested without a
    /// registry. A subkey is the empty string for the root Prompts key, or
    /// <see cref="PromptStore.ButtonPromptsSubKey"/> or <see cref="PromptStore.SectionsSubKey"/>.
    /// <para>
    /// A read does not throw: what is missing, unreadable or of another type reads as false or as an empty list.
    /// Settings are read while the pane is built, and an exception there costs the person the pane. A write may throw;
    /// the store tells its caller, so that nobody is told "saved" of a write that failed.
    /// </para>
    /// </summary>
    public interface IPromptRegistry
    {
        /// <summary>
        /// Reads a string value. False when it is absent or no string, which keeps absent (the six shipped buttons)
        /// apart from empty (the person removed them all).
        /// </summary>
        bool TryReadString(string subKey, string valueName, out string value);

        /// <summary>Reads a DWORD value. False when absent or not a DWORD.</summary>
        bool TryReadDword(string subKey, string valueName, out int value);

        /// <summary>Creates the key if needed and writes a string value.</summary>
        void WriteString(string subKey, string valueName, string value);

        /// <summary>Creates the key if needed and writes a DWORD value.</summary>
        void WriteDword(string subKey, string valueName, int value);

        /// <summary>Deletes a value. A value that is already absent is not an error.</summary>
        void DeleteValue(string subKey, string valueName);

        /// <summary>
        /// The names of the values under <paramref name="subKey"/>; an empty list when there is no such key. A new
        /// list, so that the caller may delete while it goes through it.
        /// </summary>
        IList<string> ListValueNames(string subKey);
    }

    /// <summary>
    /// What became of a save: done, or messages for the person. It is returned and not thrown, because a button name
    /// that cannot be is an ordinary thing to type. A write that the registry refused is a message as well.
    /// </summary>
    public sealed class PromptValidationResult
    {
        private static readonly PromptValidationResult _ok =
            new PromptValidationResult(new List<string>());

        private readonly ReadOnlyCollection<string> _errors;

        private PromptValidationResult(IList<string> errors)
        {
            _errors = new ReadOnlyCollection<string>(new List<string>(errors));
        }

        public static PromptValidationResult Ok()
        {
            return _ok;
        }

        /// <summary>
        /// A failure with at least one message. Without any it gets a general one, so that it never counts as a
        /// success.
        /// </summary>
        public static PromptValidationResult Failed(params string[] errors)
        {
            var list = new List<string>();
            if (errors != null)
            {
                foreach (string error in errors)
                {
                    if (!string.IsNullOrEmpty(error))
                        list.Add(error);
                }
            }
            if (list.Count == 0)
                list.Add("The prompt settings could not be saved.");
            return new PromptValidationResult(list);
        }

        /// <summary>True when nothing was rejected and everything asked for was written.</summary>
        public bool Succeeded
        {
            get { return _errors.Count == 0; }
        }

        /// <summary>Messages fit to show a user. Empty when <see cref="Succeeded"/>.</summary>
        public IList<string> Errors
        {
            get { return _errors; }
        }

        /// <summary>All messages on separate lines; empty string when there are none.</summary>
        public string Message
        {
            get { return string.Join(Environment.NewLine, _errors); }
        }
    }

    /// <summary>
    /// The prompts and quick buttons as the person has them, stored as differences only: a text that equals the shipped
    /// one is not written, and is deleted where it is there. So where nothing is stored the text in
    /// <see cref="PromptDefaults"/> counts, and a better one reaches everybody who did not edit it.
    /// <see cref="PromptStore"/> is this class over HKCU.
    /// <para>
    /// A button is its name. The stored list of names, when there is one, says which buttons there are and in which
    /// order; without it they are the six shipped ones, and an empty list is no buttons. A prompt is a value named
    /// after its button, so a button that is renamed leaves its old value behind, and every save deletes the values
    /// that no button in the list has. Names are compared without case, as the registry does, and two that are equal
    /// then are refused.
    /// </para>
    /// </summary>
    public sealed class PromptStoreCore
    {
        private readonly IPromptRegistry _registry;
        private readonly object _gate = new object();

        /// <summary>Raised after a write that succeeded.</summary>
        public event EventHandler Changed = delegate { };

        public PromptStoreCore(IPromptRegistry registry)
        {
            if (registry == null)
                throw new ArgumentNullException(nameof(registry));
            _registry = registry;
        }

        // ===== Buttons =====

        /// <summary>
        /// The buttons to show, in order: those of the stored list, or the shipped six when there is none, each with
        /// its stored prompt or else the shipped one. A name with neither is left out, because its button would send
        /// Claude an empty instruction. Never throws.
        /// </summary>
        public IList<PromptButton> GetButtons()
        {
            try
            {
                string order;
                IList<string> names = _registry.TryReadString(string.Empty, PromptStore.ButtonsValueName, out order)
                    ? SplitNames(order)
                    : PromptDefaults.ButtonNames;

                var buttons = new List<PromptButton>(names.Count);
                foreach (string name in names)
                {
                    string prompt;
                    if (!TryReadButtonOverride(name, out prompt) &&
                        !PromptDefaults.TryGetButtonPrompt(name, out prompt))
                        continue;

                    buttons.Add(new PromptButton(name, prompt));
                }
                return buttons;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PromptStore.GetButtons: " + ex.Message);
                return PromptDefaults.CreateButtons();
            }
        }

        /// <summary>
        /// The names in the stored list, one per line, without blank ones and without a second one that differs only in
        /// case.
        /// </summary>
        private static IList<string> SplitNames(string order)
        {
            var names = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string rawName in order.Split('\n'))
            {
                string name = rawName.Trim();
                if (name.Length == 0)
                    continue;
                if (!seen.Add(name))
                    continue;
                names.Add(name);
            }
            return names;
        }

        /// <summary>
        /// Checks a set of buttons without writing anything, so that Settings can refuse a save before any part of it
        /// is written.
        /// </summary>
        public PromptValidationResult ValidateButtons(IEnumerable<PromptButton> buttons)
        {
            List<PromptButton> list;
            return Validate(buttons, out list);
        }

        /// <summary>
        /// Writes a set of buttons. One bad button refuses the whole set, and nothing is written. An empty set is
        /// allowed: the person removed every button.
        /// </summary>
        public PromptValidationResult SaveButtons(IEnumerable<PromptButton> buttons)
        {
            List<PromptButton> list;
            PromptValidationResult validation = Validate(buttons, out list);
            if (!validation.Succeeded)
                return validation;

            lock (_gate)
            {
                try
                {
                    var names = new List<string>(list.Count);
                    foreach (PromptButton button in list)
                        names.Add(button.Name);

                    // The prompts first, the list next, the deletions last. When a write fails half way, the buttons
                    // are then the old set or the new one, and none of them is without its prompt.
                    foreach (PromptButton button in list)
                    {
                        string shipped;
                        if (PromptDefaults.TryGetButtonPrompt(button.Name, out shipped) &&
                            PromptDefaults.SameText(button.Prompt, shipped))
                        {
                            // As shipped: with nothing stored, a better shipped text reaches this person.
                            _registry.DeleteValue(PromptStore.ButtonPromptsSubKey, button.Name);
                        }
                        else
                        {
                            _registry.WriteString(PromptStore.ButtonPromptsSubKey, button.Name, button.Prompt);
                        }
                    }

                    _registry.WriteString(string.Empty, PromptStore.ButtonsValueName,
                        string.Join("\n", names));

                    var keep = new HashSet<string>(names, StringComparer.OrdinalIgnoreCase);
                    foreach (string existing in _registry.ListValueNames(PromptStore.ButtonPromptsSubKey))
                    {
                        if (!keep.Contains(existing))
                            _registry.DeleteValue(PromptStore.ButtonPromptsSubKey, existing);
                    }

                    EnsureSchemaVersion();
                }
                catch (Exception ex)
                {
                    return WriteFailure("buttons", ex);
                }
            }

            RaiseChanged();
            return PromptValidationResult.Ok();
        }

        /// <summary>
        /// Deletes one button's stored prompt, so that the shipped one counts again. A button of the person's own has
        /// none to fall back on, and is not shown until it is saved again.
        /// </summary>
        public bool ResetButtonPrompt(string name)
        {
            if (string.IsNullOrEmpty(name))
                return false;
            return Write(delegate
            {
                _registry.DeleteValue(PromptStore.ButtonPromptsSubKey, name);
            }, "button prompt");
        }

        /// <summary>
        /// Back to the six shipped buttons: the list and every stored prompt go, and with them the person's own
        /// buttons. The sections stay.
        /// </summary>
        public bool RestoreDefaultButtons()
        {
            return Write(delegate
            {
                // The prompts first, the list last: when that fails half way, the person's own buttons have shipped
                // prompts. The other way round, the shipped buttons would answer with edited ones.
                foreach (string existing in _registry.ListValueNames(PromptStore.ButtonPromptsSubKey))
                    _registry.DeleteValue(PromptStore.ButtonPromptsSubKey, existing);
                _registry.DeleteValue(string.Empty, PromptStore.ButtonsValueName);
            }, "buttons");
        }

        /// <summary>
        /// Whether this button, as it is stored, is not what OutlookAI ships: it has another name, or another prompt.
        /// </summary>
        public bool IsButtonCustomized(string name)
        {
            if (string.IsNullOrEmpty(name) || name.Trim().Length == 0)
                return false;
            if (!PromptDefaults.IsDefaultButtonName(name))
                return true;

            try
            {
                string stored;
                if (!TryReadButtonOverride(name, out stored))
                    return false;

                string shipped;
                PromptDefaults.TryGetButtonPrompt(name, out shipped);
                return !PromptDefaults.SameText(stored, shipped);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PromptStore.IsButtonCustomized: " + ex.Message);
                return false;
            }
        }

        // ===== Sections =====

        /// <summary>
        /// The text of a section: the person's own when one is stored, else the shipped one. One that is stored empty
        /// stays empty, because a person who clears a section wants it out. Never throws.
        /// </summary>
        public string GetSection(PromptSection section)
        {
            try
            {
                string stored;
                if (_registry.TryReadString(PromptStore.SectionsSubKey, SectionValueName(section), out stored))
                    return stored;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PromptStore.GetSection: " + ex.Message);
            }
            return PromptDefaults.GetSection(section);
        }

        /// <summary>Stores an edited section. A text that equals the shipped one deletes what was stored.</summary>
        public bool SetSection(PromptSection section, string text)
        {
            string value = text == null ? string.Empty : text;
            if (PromptDefaults.SameText(value, PromptDefaults.GetSection(section)))
                return ResetSection(section);

            return Write(delegate
            {
                _registry.WriteString(PromptStore.SectionsSubKey, SectionValueName(section), value);
            }, "prompt section");
        }

        /// <summary>Drops a section override, restoring the shipped text.</summary>
        public bool ResetSection(PromptSection section)
        {
            return Write(delegate
            {
                _registry.DeleteValue(PromptStore.SectionsSubKey, SectionValueName(section));
            }, "prompt section");
        }

        /// <summary>Whether a section has a stored override whose text differs from the shipped one.</summary>
        public bool IsSectionCustomized(PromptSection section)
        {
            try
            {
                string stored;
                if (!_registry.TryReadString(PromptStore.SectionsSubKey, SectionValueName(section), out stored))
                    return false;
                return !PromptDefaults.SameText(stored, PromptDefaults.GetSection(section));
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PromptStore.IsSectionCustomized: " + ex.Message);
                return false;
            }
        }

        // ===== Internals =====

        private bool TryReadButtonOverride(string name, out string prompt)
        {
            prompt = string.Empty;
            string stored;
            if (!_registry.TryReadString(PromptStore.ButtonPromptsSubKey, name, out stored))
                return false;
            // A blank prompt is no instruction: a shipped button then has its shipped one.
            if (string.IsNullOrEmpty(stored) || stored.Trim().Length == 0)
                return false;
            prompt = stored;
            return true;
        }

        private PromptValidationResult Validate(IEnumerable<PromptButton> buttons, out List<PromptButton> accepted)
        {
            accepted = new List<PromptButton>();
            if (buttons == null)
                return PromptValidationResult.Failed("No buttons were supplied.");

            var errors = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (PromptButton button in buttons)
            {
                if (button == null)
                {
                    errors.Add("A button was missing.");
                    continue;
                }

                string name = button.Name;
                if (string.IsNullOrEmpty(name) || name.Trim().Length == 0)
                {
                    errors.Add("A button name cannot be empty.");
                    continue;
                }
                if (name.IndexOf('\n') >= 0 || name.IndexOf('\r') >= 0 || name.IndexOf('\t') >= 0)
                {
                    // The list is one value with a name per line, so a line break would make two buttons of one.
                    errors.Add("Button name \"" + Describe(name) + "\" cannot contain line breaks or tabs.");
                    continue;
                }
                if (name != name.Trim())
                {
                    errors.Add("Button name \"" + name + "\" cannot start or end with a space.");
                    continue;
                }
                if (name.Length > PromptDefaults.MaxButtonNameLength)
                {
                    errors.Add("Button name \"" + name + "\" is longer than " +
                        PromptDefaults.MaxButtonNameLength + " characters.");
                    continue;
                }
                if (!seen.Add(name))
                {
                    errors.Add("There is more than one button named \"" + name +
                        "\". Button names must be unique, and they are not case sensitive.");
                    continue;
                }
                if (string.IsNullOrEmpty(button.Prompt) || button.Prompt.Trim().Length == 0)
                {
                    errors.Add("The prompt for \"" + name + "\" cannot be empty.");
                    continue;
                }

                accepted.Add(button);
            }

            if (errors.Count > 0)
            {
                accepted.Clear();
                return PromptValidationResult.Failed(errors.ToArray());
            }
            return PromptValidationResult.Ok();
        }

        /// <summary>Value name for a section: the enum name, which is the registry layout.</summary>
        private static string SectionValueName(PromptSection section)
        {
            return section.ToString();
        }

        private static string Describe(string name)
        {
            return name.Replace("\r", " ").Replace("\n", " ").Replace("\t", " ").Trim();
        }

        /// <summary>
        /// One write under the lock, with the version of the layout. It reports a failure and does not throw, and
        /// raises <see cref="Changed"/> only when it succeeded.
        /// </summary>
        private bool Write(Action write, string what)
        {
            lock (_gate)
            {
                try
                {
                    write();
                    EnsureSchemaVersion();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PromptStore write (" + what + "): " + ex.Message);
                    return false;
                }
            }
            RaiseChanged();
            return true;
        }

        private PromptValidationResult WriteFailure(string what, Exception ex)
        {
            Debug.WriteLine("PromptStore write (" + what + "): " + ex.Message);
            return PromptValidationResult.Failed(
                "The prompt settings could not be saved: " + ex.Message);
        }

        /// <summary>
        /// Writes the version of the layout unless it is there. Nothing reads it; it is there for a later layout to
        /// tell an old store by.
        /// </summary>
        private void EnsureSchemaVersion()
        {
            int stored;
            if (_registry.TryReadDword(string.Empty, PromptStore.SchemaVersionValueName, out stored) &&
                stored == PromptStore.SchemaVersion)
                return;
            _registry.WriteDword(string.Empty, PromptStore.SchemaVersionValueName, PromptStore.SchemaVersion);
        }

        private void RaiseChanged()
        {
            try
            {
                Changed(this, EventArgs.Empty);
            }
            catch (Exception ex)
            {
                // A pane that could not rebuild its buttons does not make the save a failed one.
                Debug.WriteLine("PromptStore.Changed handler: " + ex.Message);
            }
        }
    }

    /// <summary><see cref="IPromptRegistry"/> over HKCU. It needs no administrator rights.</summary>
    public sealed class HkcuPromptRegistry : IPromptRegistry
    {
        public bool TryReadString(string subKey, string valueName, out string value)
        {
            value = string.Empty;
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(KeyPathFor(subKey)))
                {
                    if (key == null)
                        return false;
                    var stored = key.GetValue(valueName);
                    if (stored is string text)
                    {
                        value = text;
                        return true;
                    }
                    return false;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("HkcuPromptRegistry.TryReadString: " + ex.Message);
                return false;
            }
        }

        public bool TryReadDword(string subKey, string valueName, out int value)
        {
            value = 0;
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(KeyPathFor(subKey)))
                {
                    if (key == null)
                        return false;
                    var stored = key.GetValue(valueName);
                    if (stored is int number)
                    {
                        value = number;
                        return true;
                    }
                    return false;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("HkcuPromptRegistry.TryReadDword: " + ex.Message);
                return false;
            }
        }

        public void WriteString(string subKey, string valueName, string value)
        {
            string path = KeyPathFor(subKey);
            using (var key = Registry.CurrentUser.CreateSubKey(path))
            {
                if (key == null)
                    throw new InvalidOperationException("Could not open HKCU\\" + path + " for writing.");
                key.SetValue(valueName, value == null ? string.Empty : value, RegistryValueKind.String);
            }
        }

        public void WriteDword(string subKey, string valueName, int value)
        {
            string path = KeyPathFor(subKey);
            using (var key = Registry.CurrentUser.CreateSubKey(path))
            {
                if (key == null)
                    throw new InvalidOperationException("Could not open HKCU\\" + path + " for writing.");
                key.SetValue(valueName, value, RegistryValueKind.DWord);
            }
        }

        public void DeleteValue(string subKey, string valueName)
        {
            using (var key = Registry.CurrentUser.OpenSubKey(KeyPathFor(subKey), writable: true))
            {
                if (key == null)
                    return;
                key.DeleteValue(valueName, throwOnMissingValue: false);
            }
        }

        public IList<string> ListValueNames(string subKey)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(KeyPathFor(subKey)))
                {
                    if (key == null)
                        return new List<string>();
                    return new List<string>(key.GetValueNames());
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("HkcuPromptRegistry.ListValueNames: " + ex.Message);
                return new List<string>();
            }
        }

        private static string KeyPathFor(string subKey)
        {
            return string.IsNullOrEmpty(subKey)
                ? PromptStore.KeyPath
                : PromptStore.KeyPath + "\\" + subKey;
        }
    }

    /// <summary>
    /// The prompt settings in HKCU. Static, because the pane, Settings and the mail server all need the same answer.
    /// Nothing is there until the person changes something:
    /// <code>
    /// HKCU\Software\OutlookAI\Prompts
    ///   Buttons        REG_SZ     the names of the buttons in order, one per line
    ///   SchemaVersion  REG_DWORD  the version of this layout
    ///   ButtonPrompts\ REG_SZ     a prompt, by the name of its button
    ///   Sections\      REG_SZ     a section, by its name in PromptSection
    /// </code>
    /// A value under <c>Sections</c> with any other name is left alone, and read by nobody.
    /// Nothing is remembered: every read goes to the registry, which costs little and never gives an old prompt.
    /// </summary>
    public static class PromptStore
    {
        /// <summary>Root key, under HKCU.</summary>
        public const string KeyPath = AddInServerContract.AppKeyPath + @"\Prompts";

        /// <summary>Ordered button names, one per line. Absent means the shipped six.</summary>
        public const string ButtonsValueName = "Buttons";

        /// <summary>Subkey of prompt overrides, one value per button name.</summary>
        public const string ButtonPromptsSubKey = "ButtonPrompts";

        /// <summary>Subkey of section overrides, one value per <see cref="PromptSection"/>.</summary>
        public const string SectionsSubKey = "Sections";

        /// <summary>Layout version value name.</summary>
        public const string SchemaVersionValueName = "SchemaVersion";

        /// <summary>Current layout version.</summary>
        public const int SchemaVersion = 1;

        /// <summary>
        /// Raised after a write that succeeded. Static, because several mail windows can be open, and the pane in each
        /// shows the buttons.
        /// </summary>
        public static event EventHandler Changed = delegate { };

        private static readonly PromptStoreCore _core = CreateCore();

        /// <summary>The buttons to show, in order. Never throws; never empty unless the user emptied it.</summary>
        public static IList<PromptButton> GetButtons()
        {
            return _core.GetButtons();
        }

        /// <summary>Checks a button set without writing anything.</summary>
        public static PromptValidationResult ValidateButtons(IEnumerable<PromptButton> buttons)
        {
            return _core.ValidateButtons(buttons);
        }

        /// <summary>Stores the button set: order, the prompts that differ, and a prune of the rest.</summary>
        public static PromptValidationResult SaveButtons(IEnumerable<PromptButton> buttons)
        {
            return _core.SaveButtons(buttons);
        }

        /// <summary>Drops one button's prompt override.</summary>
        public static bool ResetButtonPrompt(string name)
        {
            return _core.ResetButtonPrompt(name);
        }

        /// <summary>Back to the six shipped buttons, dropping every override and custom button.</summary>
        public static bool RestoreDefaultButtons()
        {
            return _core.RestoreDefaultButtons();
        }

        /// <summary>Whether the saved state of this button differs from what OutlookAI ships.</summary>
        public static bool IsButtonCustomized(string name)
        {
            return _core.IsButtonCustomized(name);
        }

        /// <summary>The text to use for a section: the override if stored, otherwise the shipped text.</summary>
        public static string GetSection(PromptSection section)
        {
            return _core.GetSection(section);
        }

        /// <summary>Stores an edited section; text equal to the shipped default deletes the override.</summary>
        public static bool SetSection(PromptSection section, string text)
        {
            return _core.SetSection(section, text);
        }

        /// <summary>Drops a section override, restoring the shipped text.</summary>
        public static bool ResetSection(PromptSection section)
        {
            return _core.ResetSection(section);
        }

        /// <summary>Whether a section has a stored override that differs from the shipped text.</summary>
        public static bool IsSectionCustomized(PromptSection section)
        {
            return _core.IsSectionCustomized(section);
        }

        private static PromptStoreCore CreateCore()
        {
            var core = new PromptStoreCore(new HkcuPromptRegistry());
            core.Changed += (sender, e) => Changed(null, EventArgs.Empty);
            return core;
        }
    }
}
