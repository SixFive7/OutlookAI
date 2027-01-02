// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Diagnostics;

namespace OutlookAI.Core.AddIn
{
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

        public bool Succeeded
        {
            get { return _errors.Count == 0; }
        }

        public IList<string> Errors
        {
            get { return _errors; }
        }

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
    /// <para>
    /// What does not read counts as not there: the pane is built with these, and an error there costs the person the pane. Who
    /// stores them again, or can do without them, asks with a Read that throws. What does not write is told, so that nobody hears "saved" of it.
    /// </para>
    /// </summary>
    public sealed class PromptStoreCore
    {
        private const string PromptsKeyPath = PromptStore.KeyPath + "\\" + PromptStore.ButtonPromptsSubKey;
        private const string SectionsKeyPath = PromptStore.KeyPath + "\\" + PromptStore.SectionsSubKey;

        private readonly IWindowsRegistry _registry;
        private readonly object _gate = new object();

        /// <summary>
        /// Raised after every write, also one that failed: a part of it can be stored, and every open pane shows what is.
        /// </summary>
        public event EventHandler Changed = delegate { };

        public PromptStoreCore(IWindowsRegistry registry)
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
                return Buttons(_registry.TryReadText);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("PromptStore.GetButtons: " + ex.Message);
                return PromptDefaults.CreateButtons();
            }
        }

        /// <summary>The same for whoever stores them again. Throws when something of it cannot be read.</summary>
        public IList<PromptButton> ReadButtons()
        {
            return Buttons(ReadText);
        }

        private static IList<PromptButton> Buttons(Func<string, string, string?> read)
        {
            string? order = read(PromptStore.KeyPath, PromptStore.ButtonsValueName);
            IList<string> names = order != null ? SplitNames(order) : PromptDefaults.ButtonNames;

            var buttons = new List<PromptButton>(names.Count);
            foreach (string name in names)
            {
                // A blank prompt is no instruction: a shipped button then has its shipped one.
                string prompt = read(PromptsKeyPath, name) ?? string.Empty;
                if (prompt.Trim().Length == 0 && !PromptDefaults.TryGetButtonPrompt(name, out prompt))
                    continue;

                buttons.Add(new PromptButton(name, prompt));
            }
            return buttons;
        }

        private string? ReadText(string keyPath, string valueName)
        {
            return _registry.Read(keyPath, valueName) as string;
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

            PromptValidationResult written = PromptValidationResult.Ok();
            lock (_gate)
            {
                try
                {
                    var names = new List<string>(list.Count);
                    foreach (PromptButton button in list)
                        names.Add(button.Name);

                    // The prompts first, the list next, the deletions last. When a write fails half way, the buttons
                    // are then the old set or the new one, and none of them is without a prompt. A button that is in
                    // both can have its new prompt in the old set.
                    foreach (PromptButton button in list)
                    {
                        string shipped;
                        if (PromptDefaults.TryGetButtonPrompt(button.Name, out shipped) &&
                            PromptDefaults.SameText(button.Prompt, shipped))
                        {
                            // As shipped: with nothing stored, a better shipped text reaches this person.
                            _registry.Delete(PromptsKeyPath, button.Name);
                        }
                        else
                        {
                            _registry.Write(PromptsKeyPath, button.Name, button.Prompt);
                        }
                    }

                    _registry.Write(PromptStore.KeyPath, PromptStore.ButtonsValueName,
                        string.Join("\n", names));

                    var keep = new HashSet<string>(names, StringComparer.OrdinalIgnoreCase);
                    foreach (string existing in _registry.TryValueNames(PromptsKeyPath))
                    {
                        if (!keep.Contains(existing))
                            _registry.Delete(PromptsKeyPath, existing);
                    }

                    EnsureSchemaVersion();
                }
                catch (Exception ex)
                {
                    written = WriteFailure("buttons", ex);
                }
            }

            RaiseChanged();
            return written;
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
                foreach (string existing in _registry.TryValueNames(PromptsKeyPath))
                    _registry.Delete(PromptsKeyPath, existing);
                _registry.Delete(PromptStore.KeyPath, PromptStore.ButtonsValueName);
            }, "buttons");
        }

        // ===== Sections =====

        /// <summary>
        /// The text of a section: the person's own when one is stored, else the shipped one. One that is stored empty
        /// stays empty, because a person who clears a section wants it out. Never throws.
        /// </summary>
        public string GetSection(PromptSection section)
        {
            return _registry.TryReadText(SectionsKeyPath, SectionValueName(section)) ?? PromptDefaults.GetSection(section);
        }

        /// <summary>
        /// <see cref="GetSection"/> for who stores the text again, or can do without it: it throws when the registry cannot be
        /// read, so that the shipped text is not taken for the person's.
        /// </summary>
        public string ReadSection(PromptSection section)
        {
            return ReadText(SectionsKeyPath, SectionValueName(section)) ?? PromptDefaults.GetSection(section);
        }

        /// <summary>Stores an edited section. A text that equals the shipped one deletes what was stored.</summary>
        public bool SetSection(PromptSection section, string text)
        {
            string value = text == null ? string.Empty : text;
            if (PromptDefaults.SameText(value, PromptDefaults.GetSection(section)))
                return ResetSection(section);

            return Write(delegate
            {
                _registry.Write(SectionsKeyPath, SectionValueName(section), value);
            }, "prompt section");
        }

        private bool ResetSection(PromptSection section)
        {
            return Write(delegate
            {
                _registry.Delete(SectionsKeyPath, SectionValueName(section));
            }, "prompt section");
        }

        // ===== Internals =====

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
        /// One write under the lock, with the version of the layout. It reports a failure and does not throw.
        /// </summary>
        private bool Write(Action write, string what)
        {
            bool written = false;
            lock (_gate)
            {
                try
                {
                    write();
                    EnsureSchemaVersion();
                    written = true;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("PromptStore write (" + what + "): " + ex.Message);
                }
            }
            RaiseChanged();
            return written;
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
            if (_registry.TryReadNumber(PromptStore.KeyPath, PromptStore.SchemaVersionValueName) == PromptStore.SchemaVersion)
                return;
            _registry.Write(PromptStore.KeyPath, PromptStore.SchemaVersionValueName, PromptStore.SchemaVersion);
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

    /// <summary>
    /// The one <see cref="PromptStoreCore"/> over HKCU, whose members these are. Static, because the pane, Settings and
    /// the mail server all need the same answer.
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
        public const string KeyPath = AddInServerContract.AppKeyPath + @"\Prompts";

        public const string ButtonsValueName = "Buttons";

        public const string ButtonPromptsSubKey = "ButtonPrompts";

        public const string SectionsSubKey = "Sections";

        public const string SchemaVersionValueName = "SchemaVersion";

        public const int SchemaVersion = 1;

        /// <summary>
        /// <see cref="PromptStoreCore.Changed"/>. Static, because several mail windows can be open, and the pane in each
        /// shows the buttons.
        /// </summary>
        public static event EventHandler Changed = delegate { };

        private static readonly PromptStoreCore _core = CreateCore();

        public static IList<PromptButton> GetButtons()
        {
            return _core.GetButtons();
        }

        public static IList<PromptButton> ReadButtons()
        {
            return _core.ReadButtons();
        }

        public static PromptValidationResult ValidateButtons(IEnumerable<PromptButton> buttons)
        {
            return _core.ValidateButtons(buttons);
        }

        public static PromptValidationResult SaveButtons(IEnumerable<PromptButton> buttons)
        {
            return _core.SaveButtons(buttons);
        }

        public static bool RestoreDefaultButtons()
        {
            return _core.RestoreDefaultButtons();
        }

        public static string GetSection(PromptSection section)
        {
            return _core.GetSection(section);
        }

        /// <inheritdoc cref="PromptStoreCore.ReadSection"/>
        public static string ReadSection(PromptSection section)
        {
            return _core.ReadSection(section);
        }

        public static bool SetSection(PromptSection section, string text)
        {
            return _core.SetSection(section, text);
        }

        private static PromptStoreCore CreateCore()
        {
            var core = new PromptStoreCore(WindowsRegistry.Live);
            core.Changed += (sender, e) => Changed(null, EventArgs.Empty);
            return core;
        }
    }
}
