using System.Runtime.InteropServices;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Keys and clicks sent to the desktop as a person sends them, through SendInput. On a test machine only: whoever sends
/// one first makes sure of the window that will get it. Any input counts as a person at the keyboard afterwards, so
/// <see cref="LiveOutlookRestart.Stop"/> closes no window for <see cref="LiveOutlookRestart.IdleSecondsBeforeClosing"/>.
/// </summary>
internal static class TestInput
{
    /// <summary>The left Windows key (VK_LWIN).</summary>
    internal const ushort WindowsKey = 0x5B;

    /// <summary>The left Shift key (VK_LSHIFT).</summary>
    internal const ushort ShiftKey = 0xA0;

    /// <summary>The left arrow key (VK_LEFT).</summary>
    internal const ushort LeftArrow = 0x25;

    /// <summary>The Escape key (VK_ESCAPE).</summary>
    internal const ushort EscapeKey = 0x1B;

    private const uint Mouse = 0;
    private const uint Keyboard = 1;
    private const uint ExtendedKey = 0x0001;
    private const uint KeyUp = 0x0002;
    private const uint Unicode = 0x0004;
    private const uint MouseLeftDown = 0x0002;
    private const uint MouseLeftUp = 0x0004;

    /// <summary>Types one character into whatever has the keyboard focus; false when Windows took fewer events than were sent.</summary>
    internal static bool Type(char character)
    {
        return Send(
            Key(new KEYBDINPUT { Scan = character, Flags = Unicode }),
            Key(new KEYBDINPUT { Scan = character, Flags = Unicode | KeyUp }));
    }

    /// <summary>Presses the keys in the order given, holds them together, and lets go of them in the reverse order.</summary>
    internal static bool Press(params ushort[] keys)
    {
        ArgumentNullException.ThrowIfNull(keys);
        return Send(keys.Select(k => Key(new KEYBDINPUT { Vk = k, Flags = FlagsOf(k) }))
            .Concat(keys.Reverse().Select(k => Key(new KEYBDINPUT { Vk = k, Flags = FlagsOf(k) | KeyUp })))
            .ToArray());
    }

    /// <summary>Moves the pointer to a point of the screen and clicks the left button there.</summary>
    internal static bool Click(int x, int y)
    {
        if (!SetCursorPos(x, y))
        {
            return false;
        }

        Thread.Sleep(150);
        return Send(
            new INPUT { Type = Mouse, Data = new InputUnion { Mouse = new MOUSEINPUT { Flags = MouseLeftDown } } },
            new INPUT { Type = Mouse, Data = new InputUnion { Mouse = new MOUSEINPUT { Flags = MouseLeftUp } } });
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
        return SendInput((uint)inputs.Length, inputs, Marshal.SizeOf<INPUT>()) == inputs.Length;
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

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetCursorPos(int x, int y);
}
