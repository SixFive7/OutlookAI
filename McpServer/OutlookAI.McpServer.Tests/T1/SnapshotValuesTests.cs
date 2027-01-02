// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.Json;
using System.Text.Json.Nodes;

using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the COM host hands to the server is built from arguments and read from properties. Every value has to stand in the
/// property of its name: two texts in each other's place compile, cross the pipe, and a person reads a sender where a subject
/// was. So each class that crosses the pipe is built with one value changed at a time, here and on the other side of the pipe.
/// </summary>
public sealed class SnapshotValuesTests
{
    /// <summary>The classes that the operations of a session take or give, and what outlook_health shows of the COM host.</summary>
    private static readonly SortedDictionary<string, Type> Snapshots = Crossing();

    public static TheoryData<string> AllSnapshots() => new(Snapshots.Keys);

    [Theory]
    [MemberData(nameof(AllSnapshots))]
    public void EveryValue_StandsUnderItsOwnName_OnBothSidesOfThePipe(string snapshot)
    {
        Type type = Snapshots[snapshot];
        ParameterInfo[] parameters = ConstructorOf(type)!.GetParameters();
        for (int changed = 0; changed < parameters.Length; changed++)
        {
            object?[] given = parameters.Select((p, i) => ValueOf(p.ParameterType, other: i == changed)).ToArray();
            object here = ConstructorOf(type)!.Invoke(given);
            string json = JsonSerializer.Serialize(here, type, ComHostProtocol.Json);
            object there = JsonSerializer.Deserialize(json, type, ComHostProtocol.Json)!;
            JsonObject wire = JsonNode.Parse(json)!.AsObject();
            for (int i = 0; i < parameters.Length; i++)
            {
                string name = parameters[i].Name!;
                PropertyInfo? property = type.GetProperty(char.ToUpperInvariant(name[0]) + name[1..]);
                Assert.True(property != null, type.Name + " has no property for '" + name + "'.");
                string expected = Shown(given[i]);
                Assert.Equal((name, expected), (name, Shown(property.GetValue(here))));
                Assert.Equal((name, expected), (name, Shown(property.GetValue(there))));
                Assert.Equal((name, expected), (name, Shown(wire[name])));
            }
        }
    }

    [Fact]
    public void TheClassesThatCross_AreTheOnesTheOperationsName()
    {
        // A control: with an empty list nothing above would be looked at.
        foreach (Type type in new[]
        {
            typeof(ComMailBrief), typeof(ComSearchFields), typeof(ComItemDetail), typeof(ComAttachmentInfo), typeof(ComStoreDetail),
            typeof(ComSendableDraftState), typeof(ComDraftDelivery), typeof(ComDraftUpdateResult), typeof(ComContact), typeof(ComFolderRow),
            typeof(ComServerFolder), typeof(ComAccountConnection), typeof(ComMailMarks), typeof(ComRecipientInfo), typeof(ComHostDiagnostics),
        })
        {
            Assert.Contains(type.Name, Snapshots.Keys);
        }
    }

    private static SortedDictionary<string, Type> Crossing()
    {
        SortedDictionary<string, Type> found = new(StringComparer.Ordinal);
        Queue<Type> next = new(typeof(IOutlookSession).GetMethods()
            .SelectMany(m => m.GetParameters().Select(p => p.ParameterType).Append(m.ReturnType))
            .Append(typeof(ComHostDiagnostics)));
        HashSet<Type> seen = new();
        while (next.TryDequeue(out Type? type))
        {
            if (!seen.Add(type))
            {
                continue;
            }

            foreach (Type part in type.HasElementType ? new[] { type.GetElementType()! } : type.GetGenericArguments())
            {
                next.Enqueue(part);
            }

            if (type.IsClass && type.Assembly.GetName().Name!.StartsWith("OutlookAI.", StringComparison.Ordinal) && ConstructorOf(type) is { } constructor)
            {
                found.Add(type.Name, type);
                foreach (ParameterInfo parameter in constructor.GetParameters())
                {
                    next.Enqueue(parameter.ParameterType);
                }
            }
        }

        return found;
    }

    /// <summary>The one public constructor; null for a class that is made in another way and has tests of its own.</summary>
    private static ConstructorInfo? ConstructorOf(Type type) => type.GetConstructors() is [{ } only] && only.GetParameters().Length > 0 ? only : null;

    /// <summary>One of two different values of a type: a class is built from those of its own parts.</summary>
    private static object? ValueOf(Type type, bool other)
    {
        if (Nullable.GetUnderlyingType(type) is { } inner)
        {
            return ValueOf(inner, other);
        }

        if (type.IsEnum)
        {
            return Enum.GetValues(type).GetValue(other ? 1 : 0);
        }

        if (type.IsGenericType)
        {
            Type[] parts = type.GetGenericArguments();
            if (parts.Length == 2)
            {
                return new Dictionary<string, string>(StringComparer.Ordinal) { ["name"] = other ? "another value" : "a value" };
            }

            Array list = Array.CreateInstance(parts[0], 1);
            list.SetValue(ValueOf(parts[0], other), 0);
            return list;
        }

        return Type.GetTypeCode(type) switch
        {
            TypeCode.String => other ? "another text" : "a text",
            TypeCode.Boolean => other,
            TypeCode.Int32 => other ? 2 : 1,
            TypeCode.Int64 => other ? 2L : 1L,
            TypeCode.DateTime => new DateTime(2026, 7, other ? 2 : 1, 12, 0, 0, DateTimeKind.Utc),
            _ => ConstructorOf(type) is { } constructor
                ? constructor.Invoke(constructor.GetParameters().Select(p => ValueOf(p.ParameterType, other)).ToArray())
                : throw new NotSupportedException("No value is made for a " + type.Name + "."),
        };
    }

    private static string Shown(object? value) => value is JsonNode node
        ? node.ToJsonString(ComHostProtocol.Json)
        : JsonSerializer.Serialize(value, value?.GetType() ?? typeof(object), ComHostProtocol.Json);
}
