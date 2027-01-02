// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Keys and clicks sent to the desktop as a person sends them, through SendInput. On a test machine only, and only into the
/// window the caller names: with another one in front, or over the point, nothing is sent and the answer is false. What is
/// sent here counts as nobody's: the stops that spare the
/// Outlook of a person at the keyboard ask <see cref="WindowProbe.PersonIdleSeconds"/>, which leaves it out.
/// </summary>
internal static class TestInput
{
    /// <summary>What this run sent itself, and when.</summary>
    internal static readonly OwnInput Own = new();

    /// <summary>The left Windows key (VK_LWIN).</summary>
    internal const ushort WindowsKey = 0x5B;

    /// <summary>The left arrow key (VK_LEFT).</summary>
    internal const ushort LeftArrow = 0x25;

    /// <summary>The Tab key (VK_TAB).</summary>
    internal const ushort TabKey = 0x09;

    private const uint Mouse = 0;
    private const uint Keyboard = 1;
    private const uint ExtendedKey = 0x0001;
    private const uint KeyUp = 0x0002;
    private const uint Unicode = 0x0004;
    private const uint MouseLeftDown = 0x0002;
    private const uint MouseLeftUp = 0x0004;
    private const uint MouseWheel = 0x0800;
    private const int WheelNotch = 120;

    /// <summary>Types one character into the window; false when Windows took fewer events than were sent.</summary>
    internal static bool Type(IntPtr window, char character)
    {
        return IsInFront(window) && Send(
            Key(new KEYBDINPUT { Scan = character, Flags = Unicode }),
            Key(new KEYBDINPUT { Scan = character, Flags = Unicode | KeyUp }));
    }

    /// <summary>Presses the keys in the order given, holds them together, and lets go of them in the reverse order.</summary>
    internal static bool Press(IntPtr window, params ushort[] keys)
    {
        ArgumentNullException.ThrowIfNull(keys);
        return IsInFront(window) && Send(keys.Select(k => Key(new KEYBDINPUT { Vk = k, Flags = FlagsOf(k) }))
            .Concat(keys.Reverse().Select(k => Key(new KEYBDINPUT { Vk = k, Flags = FlagsOf(k) | KeyUp })))
            .ToArray());
    }

    /// <summary>The top-level window, a mail's or a hint's, that is on the screen at a point.</summary>
    internal static IntPtr TopLevelAt(int x, int y) => Q149Native.GetAncestor(TestWin32.WindowFromPoint(new() { X = x, Y = y }), Q149Native.GaRoot);

    /// <summary>
    /// Moves the pointer to a point of the window, which need not be in front, and clicks the left button there, held as long
    /// as a person holds it.
    /// </summary>
    internal static bool Click(IntPtr window, int x, int y)
    {
        if (!PointsAt(window, x, y))
        {
            return false;
        }

        bool down = Send(new INPUT { Type = Mouse, Data = new InputUnion { Mouse = new MOUSEINPUT { Flags = MouseLeftDown } } });
        Thread.Sleep(100);
        return Send(new INPUT { Type = Mouse, Data = new InputUnion { Mouse = new MOUSEINPUT { Flags = MouseLeftUp } } }) && down;
    }

    /// <summary>Moves the pointer to a point of the window and turns the wheel there, a notch at a time; down for a number below zero.</summary>
    internal static bool TurnTheWheel(IntPtr window, int x, int y, int notches)
    {
        if (!PointsAt(window, x, y))
        {
            return false;
        }

        bool all = true;
        for (int i = 0; i < Math.Abs(notches); i++)
        {
            uint turned = unchecked((uint)(Math.Sign(notches) * WheelNotch));
            all &= Send(new INPUT { Type = Mouse, Data = new InputUnion { Mouse = new MOUSEINPUT { MouseData = turned, Flags = MouseWheel } } });
            Thread.Sleep(50);
        }

        return all;
    }

    private static bool IsInFront(IntPtr window) => window != IntPtr.Zero && TestWin32.GetForegroundWindow() == window;

    /// <summary>Moves the pointer there, lets what comes up under it come up, and says whether the window is still what shows.</summary>
    private static bool PointsAt(IntPtr window, int x, int y)
    {
        if (window == IntPtr.Zero || !TestWin32.SetCursorPos(x, y))
        {
            return false;
        }

        Thread.Sleep(150);
        return TopLevelAt(x, y) == window;
    }

    private static uint FlagsOf(ushort key)
    {
        return key is WindowsKey or LeftArrow ? ExtendedKey : 0;
    }

    private static INPUT Key(KEYBDINPUT key)
    {
        return new INPUT { Type = Keyboard, Data = new InputUnion { Keyboard = key } };
    }

    private static bool Send(params INPUT[] inputs)
    {
        return Own.Send(() => SendInput((uint)inputs.Length, inputs, Marshal.SizeOf<INPUT>()) == inputs.Length, WindowProbe.LastInputTick);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct INPUT
    {
        public uint Type;
        public InputUnion Data;
    }

    [StructLayout(LayoutKind.Explicit)]
    private struct InputUnion
    {
        [FieldOffset(0)]
        public MOUSEINPUT Mouse;

        [FieldOffset(0)]
        public KEYBDINPUT Keyboard;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MOUSEINPUT
    {
        public int Dx;
        public int Dy;
        public uint MouseData;
        public uint Flags;
        public uint Time;
        public IntPtr ExtraInfo;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct KEYBDINPUT
    {
        public ushort Vk;
        public ushort Scan;
        public uint Flags;
        public uint Time;
        public IntPtr ExtraInfo;
    }

    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint SendInput(uint count, INPUT[] inputs, int size);
}

/// <summary>
/// Tells a person's keys and clicks from the ones the run sent itself, by the tick of the last input that Windows keeps: one
/// that lies in the time of the run's own last sending is the run's, and the person's last one is what stood there before.
/// </summary>
internal sealed class OwnInput
{
    /// <summary>How long after a sending Windows may still count it: twice its clock's step, and then some.</summary>
    internal const int SettlesWithinMs = 50;

    /// <summary>The clock Windows' own tick of the last input is of: on another a key sent now can lie before its sending.</summary>
    internal static readonly Func<int> Clock = TestWin32.GetTickCount;

    private readonly object _gate = new();
    private int? _persons;
    private int _from;
    private int _until;
    private bool _sent;

    /// <summary>Sends, and remembers when; <paramref name="lastInput"/> reads the tick of the desktop's last input.</summary>
    internal bool Send(Func<bool> send, Func<int?> lastInput) => Send(send, lastInput, Clock);

    internal bool Send(Func<bool> send, Func<int?> lastInput, Func<int> clock)
    {
        lock (_gate)
        {
            _persons = LastOfAPerson(lastInput());
            _from = clock();
            bool all = send();
            _until = clock() + SettlesWithinMs;
            _sent = true;
            return all;
        }
    }

    /// <summary>The tick of a person's last input, given that of the last input of all; null when nobody knows.</summary>
    internal int? LastOfAPerson(int? last)
    {
        lock (_gate)
        {
            return last is int tick && _sent && tick - _from >= 0 && _until - tick >= 0 ? _persons : last;
        }
    }
}
