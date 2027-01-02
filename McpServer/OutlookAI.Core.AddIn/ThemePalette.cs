// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Drawing;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The colours of what the add-in draws itself, the AI pane and OutlookAI Settings, for each of the three looks it can
    /// have: light, dark, and a contrast theme of Windows. T1/ThemePaletteTests holds every text colour to 4.5 to 1 against
    /// what it stands on, the least WCAG 2.1 asks for text of this size.
    /// </summary>
    public sealed class ThemePalette
    {
        private ThemePalette()
        {
        }

        public bool IsDark { get; private set; }

        /// <summary>
        /// Buttons are plain areas in this palette's colours, not Windows' own. Its own are light in the dark look, and
        /// in a contrast theme it lights up the one with the keyboard, on which our own text colour is white on light
        /// blue.
        /// </summary>
        public bool PlainButtons { get; private set; }

        public Color Background { get; private set; }
        public Color TextBoxBackground { get; private set; }
        public Color Text { get; private set; }
        public Color SecondaryText { get; private set; }
        public Color Accent { get; private set; }
        public Color Border { get; private set; }
        public Color StatusError { get; private set; }
        public Color StatusSuccess { get; private set; }
        public Color LinkError { get; private set; }
        public Color ButtonFace { get; private set; }
        public Color ButtonText { get; private set; }

        /// <summary>The caption of a button that is switched off: fainter than <see cref="ButtonText"/>, and still to be read.</summary>
        public Color SwitchedOffText { get; private set; }

        /// <summary>
        /// A tab that is not selected: the button face pushed towards the border colour. In the light look the background
        /// is (250,249,248) and the button face (240,240,240), ten units apart, which is not enough on its own to say "this
        /// tab is behind the page". In the dark one they are 23 apart and the push only helps.
        /// </summary>
        public Color RestingTab
        {
            get { return Blend(ButtonFace, Border, 0.35); }
        }

        public static readonly ThemePalette Light = new ThemePalette
        {
            Background = Color.FromArgb(250, 249, 248),
            TextBoxBackground = SystemColors.Window,
            Text = SystemColors.ControlText,
            SecondaryText = Color.FromArgb(96, 94, 92),
            Accent = Color.FromArgb(0, 103, 192),
            Border = SystemColors.ControlDark,
            StatusError = Color.DarkRed,
            StatusSuccess = Color.DarkGreen,
            LinkError = Color.Firebrick,
            ButtonFace = SystemColors.ButtonFace,
            ButtonText = SystemColors.ControlText,
            SwitchedOffText = SystemColors.GrayText
        };

        public static readonly ThemePalette Dark = new ThemePalette
        {
            IsDark = true,
            PlainButtons = true,
            Background = Color.FromArgb(32, 32, 32),
            TextBoxBackground = Color.FromArgb(51, 51, 55),
            Text = Color.FromArgb(230, 230, 230),
            SecondaryText = Color.FromArgb(160, 160, 160),
            Accent = Color.FromArgb(75, 156, 245),
            Border = Color.FromArgb(70, 70, 74),
            StatusError = Color.FromArgb(255, 120, 120),
            StatusSuccess = Color.FromArgb(120, 220, 120),
            LinkError = Color.FromArgb(255, 140, 140),
            ButtonFace = Color.FromArgb(55, 55, 60),
            ButtonText = Color.FromArgb(230, 230, 230),
            SwitchedOffText = Color.FromArgb(140, 140, 140)
        };

        /// <summary>
        /// A contrast theme of Windows: the person chose every colour there, so every colour is Windows' own and none
        /// is ours. The light look mixes the two, which in a dark contrast theme gives white text on a light
        /// background.
        /// </summary>
        public static readonly ThemePalette Contrast = new ThemePalette
        {
            PlainButtons = true,
            Background = SystemColors.Window,
            TextBoxBackground = SystemColors.Window,
            Text = SystemColors.WindowText,
            SecondaryText = SystemColors.WindowText,
            Accent = SystemColors.HotTrack,
            Border = SystemColors.WindowText,
            StatusError = SystemColors.WindowText,
            StatusSuccess = SystemColors.WindowText,
            LinkError = SystemColors.HotTrack,
            ButtonFace = SystemColors.Window,
            ButtonText = SystemColors.WindowText,
            SwitchedOffText = SystemColors.GrayText
        };

        /// <summary>A contrast theme of Windows comes before what Office or Windows says of light and dark.</summary>
        public static ThemePalette For(bool contrastTheme, bool dark)
        {
            return contrastTheme ? Contrast : dark ? Dark : Light;
        }

        /// <summary>A step from one colour towards another, 0 to 1.</summary>
        public static Color Blend(Color from, Color to, double amount)
        {
            double a = Math.Max(0, Math.Min(1, amount));
            return Color.FromArgb(
                (int)Math.Round(from.R + (to.R - from.R) * a),
                (int)Math.Round(from.G + (to.G - from.G) * a),
                (int)Math.Round(from.B + (to.B - from.B) * a));
        }
    }
}
