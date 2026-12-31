// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;

// For the practice of a chat that is open across an update (RehearsalPractice.ps1): the real Claude Code and the real Codex on a
// test guest, with no login and no network. They ask this program for the model's answers, on the guest itself. C# 5, for
// Windows' own compiler: the guest compiles it, and nothing is installed for it.
//
//   serve <port> <log>          answers as the two AI services do. Asked "Which mail accounts are there? [tag]", it has the chat
//                               call the mail tool list_accounts, and repeats what that said; an answer that says the call
//                               still runs is waited for, as it asks. One line in the log per request.
//   read <process> <file>       what a person reads in that program's console window, into the file
//   type <process> <base64>     types a text into it and presses Enter; an empty text is Enter alone
internal static class OpenChat
{
    private const string Tool = "list_accounts";

    private static int Main(string[] args)
    {
        if (args.Length == 3 && args[0] == "serve") { Serve(args[1], args[2]); return 0; }
        if (args.Length == 3 && args[0] == "read") { return ReadConsole(uint.Parse(args[1]), args[2]); }
        if (args.Length >= 2 && args[0] == "type") { return TypeInto(uint.Parse(args[1]), args.Length > 2 ? Encoding.UTF8.GetString(Convert.FromBase64String(args[2])) : ""); }
        return 2;
    }

    // ---- the two AI services

    private static readonly object LogLock = new object();
    private static readonly HashSet<string> Kept = new HashSet<string>();
    private static string _log;
    private static int _calls;

    private static JavaScriptSerializer Json() { return new JavaScriptSerializer { MaxJsonLength = int.MaxValue, RecursionLimit = 1000 }; }

    private static void Serve(string port, string log)
    {
        _log = log;
        HttpListener listener = new HttpListener();
        listener.Prefixes.Add("http://localhost:" + port + "/");
        listener.Start();
        while (true)
        {
            HttpListenerContext context = listener.GetContext();
            ThreadPool.QueueUserWorkItem(delegate
            {
                try { Answer(context); }
                catch (Exception ex) { Note(Entry("failed", "", ex.GetType().Name + ": " + ex.Message)); }
                finally { try { context.Response.Close(); } catch (Exception) { } }
            });
        }
    }

    private static Dictionary<string, object> Entry(string service, string tag, string did)
    {
        Dictionary<string, object> e = new Dictionary<string, object>();
        e["utc"] = DateTime.UtcNow.ToString("o");
        e["service"] = service;
        e["tag"] = tag;
        e["did"] = did;
        return e;
    }

    private static void Note(Dictionary<string, object> entry)
    {
        lock (LogLock) { File.AppendAllText(_log, Json().Serialize(entry) + "\r\n"); }
    }

    private static void Answer(HttpListenerContext context)
    {
        string path = context.Request.Url.AbsolutePath;
        string body;
        using (StreamReader reader = new StreamReader(context.Request.InputStream, Encoding.UTF8)) { body = reader.ReadToEnd(); }
        bool anthropic = path == "/v1/messages";
        if (path == "/v1/messages/count_tokens") { Send(context, "application/json", "{\"input_tokens\":100}"); return; }
        if (!anthropic && path != "/v1/responses")
        {
            Note(Entry("other", "", context.Request.HttpMethod + " " + path));
            context.Response.StatusCode = 404;
            Send(context, "application/json", "{\"type\":\"error\",\"error\":{\"type\":\"not_found_error\",\"message\":\"The stand-in for the AI services has no " + path + "\"}}");
            return;
        }

        Dictionary<string, object> request = (Dictionary<string, object>)Json().DeserializeObject(body);
        Conversation c = anthropic ? FromMessages(request) : FromResponses(request);
        string service = anthropic ? "Claude" : "OpenAI";
        Match running = Regex.Match(c.Result ?? "", @"still_running.*?call\\*""\s*:\s*\\*""([^""\\]+)");
        if (running.Success && c.WaitName != null) { c.Result = null; c.ToolName = c.WaitName; c.Input = "{\"call\":" + Quoted(running.Groups[1].Value) + "}"; }
        bool calls = c.Tag.Length > 0 && c.Result == null && c.ToolName != null;
        string says = c.Tag.Length == 0 || c.Tools.Count == 0 ? "Mail accounts"
            : c.Result != null ? "The mail server says: " + Short(c.Result, 240)
            : "I have no mail tools now.";

        // A request without tools is the app's own - a title for the chat, say - and no answer to the person.
        Dictionary<string, object> entry = Entry(service, c.Tag, c.Tools.Count == 0 ? "side question" : calls ? "calls the tool" : c.Tag.Length > 0 ? "answers" : "other question");
        entry["hasTool"] = c.ToolName != null;
        entry["result"] = Short(c.Result ?? "", 4000);
        entry["says"] = calls ? "" : says;
        entry["tools"] = Short(string.Join(" ", c.Tools.ToArray()), 3000);
        lock (LogLock)
        {
            if (c.Tools.Count > 0 && Kept.Add(service)) { File.WriteAllText(_log + ".first-" + service + ".json", body); }
        }

        string id = Interlocked.Increment(ref _calls).ToString("0000");
        object stream;
        bool streams = !anthropic || (request.TryGetValue("stream", out stream) && stream is bool && (bool)stream);
        string model = request.ContainsKey("model") ? Convert.ToString(request["model"]) : "stand-in";
        if (anthropic) { SendMessage(context, id, model, streams, calls ? c : null, says); }
        else { SendResponse(context, id, calls ? c : null, says); }
        // After it is sent: who reads the log goes on from this line.
        Note(entry);
    }

    private sealed class Conversation
    {
        public string Tag = "";
        public string Result;
        public string ToolName;
        public string WaitName;
        public string ToolNamespace;
        public string Input = "{}";
        public readonly List<string> Tools = new List<string>();

        // The two tools this program asks for, by what the app calls them.
        public void Take(string full, string name, string space)
        {
            if (!full.Contains("outlookai")) { return; }
            if (full.EndsWith("__" + Tool)) { ToolName = name; ToolNamespace = space; }
            if (full.EndsWith("__wait_for_result")) { WaitName = name; }
        }

        // A question that is asked anew has no answer yet.
        public void Text(string text)
        {
            Match m = Regex.Match(text, @"Which mail accounts are there\? \[([A-Za-z0-9-]+)\]", RegexOptions.RightToLeft);
            if (m.Success && m.Groups[1].Value != Tag) { Tag = m.Groups[1].Value; Result = null; }
        }
    }

    private static Conversation FromMessages(Dictionary<string, object> request)
    {
        Conversation c = new Conversation();
        foreach (Dictionary<string, object> message in List(request, "messages"))
        {
            if (Text(message, "role") != "user") { continue; }
            if (message["content"] is string) { c.Text((string)message["content"]); continue; }
            foreach (Dictionary<string, object> block in List(message, "content"))
            {
                if (Text(block, "type") == "text") { c.Text(Text(block, "text")); }
                if (Text(block, "type") == "tool_result") { c.Result = Flat(block.ContainsKey("content") ? block["content"] : ""); }
            }
        }
        foreach (Dictionary<string, object> tool in List(request, "tools"))
        {
            string name = Text(tool, "name");
            c.Tools.Add(name);
            c.Take(name, name, null);
        }
        return c;
    }

    private static Conversation FromResponses(Dictionary<string, object> request)
    {
        Conversation c = new Conversation();
        foreach (Dictionary<string, object> item in List(request, "input"))
        {
            string type = Text(item, "type");
            if (type == "function_call_output") { c.Result = Flat(item["output"]); }
            if (Text(item, "role") == "user") { c.Text(Flat(item["content"])); }
        }
        foreach (Dictionary<string, object> tool in List(request, "tools"))
        {
            string name = Text(tool, "name");
            c.Tools.Add(Text(tool, "type") + ":" + name);
            c.Take(name, name, null);
            if (Text(tool, "type") != "namespace") { continue; }
            foreach (Dictionary<string, object> inner in List(tool, "tools"))
            {
                c.Tools.Add(name + "/" + Text(inner, "name"));
                c.Take(name + "__" + Text(inner, "name"), Text(inner, "name"), name);
            }
        }
        return c;
    }

    private static IEnumerable<Dictionary<string, object>> List(Dictionary<string, object> of, string name)
    {
        object found;
        object[] list = of.TryGetValue(name, out found) ? found as object[] : null;
        if (list == null) { yield break; }
        foreach (object item in list) { Dictionary<string, object> d = item as Dictionary<string, object>; if (d != null) { yield return d; } }
    }

    private static string Text(Dictionary<string, object> of, string name)
    {
        object found;
        return of.TryGetValue(name, out found) && found != null ? Convert.ToString(found) : "";
    }

    // A text, or the texts of a list of parts, one after the other.
    private static string Flat(object value)
    {
        if (value is string) { return (string)value; }
        Dictionary<string, object> d = value as Dictionary<string, object>;
        if (d != null) { return d.ContainsKey("text") ? Text(d, "text") : Json().Serialize(d); }
        object[] list = value as object[];
        if (list == null) { return Convert.ToString(value); }
        List<string> parts = new List<string>();
        foreach (object item in list) { parts.Add(Flat(item)); }
        return string.Join("\n", parts.ToArray());
    }

    private static string Short(string text, int most)
    {
        text = Regex.Replace(text, @"\s+", " ").Trim();
        return text.Length > most ? text.Substring(0, most) + "..." : text;
    }

    private static void SendMessage(HttpListenerContext context, string id, string model, bool streams, Conversation calls, string says)
    {
        bool tool = calls != null;
        string content = tool ? "{\"type\":\"tool_use\",\"id\":\"toolu_" + id + "\",\"name\":" + Quoted(calls.ToolName) + ",\"input\":" + (streams ? "{}" : calls.Input) + "}" : "{\"type\":\"text\",\"text\":" + (streams ? "\"\"" : Quoted(says)) + "}";
        string start = "{\"id\":\"msg_" + id + "\",\"type\":\"message\",\"role\":\"assistant\",\"model\":" + Quoted(model) + ",\"content\":[" + (streams ? "" : content) + "],\"stop_reason\":"
            + (streams ? "null" : tool ? "\"tool_use\"" : "\"end_turn\"") + ",\"stop_sequence\":null,\"usage\":{\"input_tokens\":100,\"output_tokens\":10}}";
        if (!streams) { Send(context, "application/json", start); return; }
        string delta = tool ? "{\"type\":\"input_json_delta\",\"partial_json\":" + Quoted(calls.Input) + "}" : "{\"type\":\"text_delta\",\"text\":" + Quoted(says) + "}";
        SendEvents(context,
            "{\"type\":\"message_start\",\"message\":" + start + "}",
            "{\"type\":\"content_block_start\",\"index\":0,\"content_block\":" + content + "}",
            "{\"type\":\"content_block_delta\",\"index\":0,\"delta\":" + delta + "}",
            "{\"type\":\"content_block_stop\",\"index\":0}",
            "{\"type\":\"message_delta\",\"delta\":{\"stop_reason\":\"" + (tool ? "tool_use" : "end_turn") + "\",\"stop_sequence\":null},\"usage\":{\"output_tokens\":10}}",
            "{\"type\":\"message_stop\"}");
    }

    private static void SendResponse(HttpListenerContext context, string id, Conversation calls, string says)
    {
        string item = calls != null
            ? "{\"type\":\"function_call\",\"id\":\"fc_" + id + "\",\"call_id\":\"call_" + id + "\"," + (calls.ToolNamespace != null ? "\"namespace\":" + Quoted(calls.ToolNamespace) + "," : "") + "\"name\":" + Quoted(calls.ToolName) + ",\"arguments\":" + Quoted(calls.Input) + "}"
            : "{\"type\":\"message\",\"role\":\"assistant\",\"id\":\"msg_" + id + "\",\"content\":[{\"type\":\"output_text\",\"text\":" + Quoted(says) + "}]}";
        SendEvents(context,
            "{\"type\":\"response.created\",\"response\":{\"id\":\"resp_" + id + "\"}}",
            "{\"type\":\"response.output_item.done\",\"output_index\":0,\"item\":" + item + "}",
            "{\"type\":\"response.completed\",\"response\":{\"id\":\"resp_" + id + "\",\"usage\":{\"input_tokens\":100,\"input_tokens_details\":null,\"output_tokens\":10,\"output_tokens_details\":null,\"total_tokens\":110}}}");
    }

    private static string Quoted(string text) { return Json().Serialize(text); }

    // Server-sent events, each under the name that stands in it as its type.
    private static void SendEvents(HttpListenerContext context, params string[] events)
    {
        StringBuilder all = new StringBuilder();
        foreach (string e in events) { all.Append("event: ").Append(Regex.Match(e, "\"type\":\"([^\"]+)\"").Groups[1].Value).Append("\ndata: ").Append(e).Append("\n\n"); }
        Send(context, "text/event-stream", all.ToString());
    }

    private static void Send(HttpListenerContext context, string type, string text)
    {
        byte[] bytes = Encoding.UTF8.GetBytes(text);
        context.Response.ContentType = type;
        context.Response.ContentLength64 = bytes.Length;
        if (context.Request.HttpMethod != "HEAD") { context.Response.OutputStream.Write(bytes, 0, bytes.Length); }
        context.Response.OutputStream.Close();
    }

    // ---- a program's console window

    [DllImport("kernel32.dll", SetLastError = true)] private static extern bool FreeConsole();
    [DllImport("kernel32.dll", SetLastError = true)] private static extern bool AttachConsole(uint process);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] private static extern IntPtr CreateFileW(string name, uint access, uint share, IntPtr security, uint how, uint flags, IntPtr template);
    [DllImport("kernel32.dll", SetLastError = true)] private static extern bool GetConsoleScreenBufferInfo(IntPtr screen, out ScreenInfo info);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] private static extern bool ReadConsoleOutputCharacterW(IntPtr screen, [Out] char[] text, uint length, uint at, out uint read);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)] private static extern bool WriteConsoleInputW(IntPtr keys, [In] KeyRecord[] records, uint count, out uint written);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern short VkKeyScanW(char c);

    [StructLayout(LayoutKind.Sequential)]
    private struct ScreenInfo { public short Width, Height, CursorX, CursorY; public ushort Colours; public short Left, Top, Right, Bottom, MostWide, MostHigh; }

    // INPUT_RECORD with its KEY_EVENT_RECORD.
    [StructLayout(LayoutKind.Explicit, Size = 20)]
    private struct KeyRecord
    {
        [FieldOffset(0)] public ushort Type;
        [FieldOffset(4)] public int Down;
        [FieldOffset(8)] public ushort Repeat;
        [FieldOffset(10)] public ushort Key;
        [FieldOffset(12)] public ushort Scan;
        [FieldOffset(14)] public ushort Letter;
        [FieldOffset(16)] public uint Control;
    }

    private static readonly IntPtr None = new IntPtr(-1);

    private static IntPtr Open(uint process, string name)
    {
        FreeConsole();
        if (!AttachConsole(process)) { return None; }
        return CreateFileW(name, 0xC0000000, 3, IntPtr.Zero, 3, 0, IntPtr.Zero);
    }

    private static int ReadConsole(uint process, string file)
    {
        IntPtr screen = Open(process, "CONOUT$");
        ScreenInfo info;
        if (screen == None || !GetConsoleScreenBufferInfo(screen, out info)) { return Marshal.GetLastWin32Error(); }
        StringBuilder all = new StringBuilder();
        for (int row = info.Top; row <= info.Bottom; row++)
        {
            char[] line = new char[info.Right - info.Left + 1];
            uint read;
            ReadConsoleOutputCharacterW(screen, line, (uint)line.Length, ((uint)(ushort)row << 16) | (ushort)info.Left, out read);
            all.Append(new string(line, 0, (int)read).Replace('\0', ' ').TrimEnd()).Append("\r\n");
        }
        File.WriteAllText(file, all.ToString().TrimEnd(), new UTF8Encoding(false));
        return 0;
    }

    private static int TypeInto(uint process, string text)
    {
        IntPtr keys = Open(process, "CONIN$");
        if (keys == None) { return Marshal.GetLastWin32Error(); }
        foreach (char c in text) { if (!Press(keys, c, (ushort)(VkKeyScanW(c) & 0xFF))) { return Marshal.GetLastWin32Error(); } Thread.Sleep(15); }
        // Both apps take keys that come close together for a paste, and an Enter among them for a new line in it.
        if (text.Length > 0) { Thread.Sleep(1500); }
        return Press(keys, '\r', 13) ? 0 : Marshal.GetLastWin32Error();
    }

    private static bool Press(IntPtr keys, char c, ushort key)
    {
        KeyRecord down = new KeyRecord { Type = 1, Down = 1, Repeat = 1, Key = key, Letter = c };
        KeyRecord up = down;
        up.Down = 0;
        uint written;
        return WriteConsoleInputW(keys, new[] { down, up }, 2, out written);
    }
}
