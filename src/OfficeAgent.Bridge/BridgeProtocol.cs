using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using System.Text.Json.Serialization.Metadata;

namespace OfficeAgent.Bridge;

/// <summary>Marks a method of <see cref="BridgeOperations"/> as an operation of the library contract.</summary>
/// <remarks>
/// The dispatch table, the contract file and the Python bindings are all read from these
/// attributes, so an operation is declared once and never wired by hand in a second place.
/// </remarks>
[AttributeUsage(AttributeTargets.Method, Inherited = false)]
internal sealed class LibraryOperationAttribute : Attribute
{
    internal LibraryOperationAttribute(string name, string description)
    {
        Name = name;
        Description = description;
    }

    internal string Name { get; }

    internal string Description { get; }
}

/// <summary>A refusal with a stable wire code, sent as a JSON-RPC error.</summary>
internal sealed class BridgeException : Exception
{
    internal BridgeException(string code, string message, JsonNode? details = null)
        : base(message)
    {
        Code = code;
        Details = details;
    }

    internal string Code { get; }

    internal JsonNode? Details { get; }
}

/// <summary>The JSON options of the bridge: the plan reader's rules for requests, camelCase out.</summary>
internal static class BridgeJson
{
    internal static readonly JsonSerializerOptions Read = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        Converters = { new JsonStringEnumConverter(allowIntegerValues: false) },
        TypeInfoResolver = new DefaultJsonTypeInfoResolver()
    };

    internal static readonly JsonSerializerOptions Write = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.Never,
        Converters = { new JsonStringEnumConverter() },
        TypeInfoResolver = new DefaultJsonTypeInfoResolver()
    };
}

/// <summary>Writes one JSON message per line to the protocol stream.</summary>
internal sealed class BridgeWriter
{
    private readonly Stream _output;

    internal BridgeWriter(Stream output) => _output = output;

    internal void Send(JsonObject message)
    {
        message["jsonrpc"] = "2.0";
        var bytes = Encoding.UTF8.GetBytes(message.ToJsonString(BridgeJson.Write) + "\n");
        _output.Write(bytes, 0, bytes.Length);
        _output.Flush();
    }

    internal void Notify(string method, object parameters) =>
        Send(new JsonObject
        {
            ["method"] = method,
            ["params"] = JsonSerializer.SerializeToNode(parameters, parameters.GetType(), BridgeJson.Write)
        });
}

/// <summary>One operation of the contract, as the dispatcher and the contract generator see it.</summary>
internal sealed class BridgeOperation
{
    private BridgeOperation(MethodInfo method, LibraryOperationAttribute attribute)
    {
        Method = method;
        Name = attribute.Name;
        Description = attribute.Description;
        RequestType = method.GetParameters() switch
        {
            [] => null,
            [var only] => only.ParameterType,
            _ => throw new InvalidOperationException($"{method.Name} must take at most one request parameter.")
        };
        var returned = method.ReturnType;
        ResultType = returned.IsGenericType && returned.GetGenericTypeDefinition() == typeof(Task<>)
            ? returned.GetGenericArguments()[0]
            : returned;
    }

    internal MethodInfo Method { get; }

    internal string Name { get; }

    internal string Description { get; }

    internal Type? RequestType { get; }

    internal Type ResultType { get; }

    /// <summary>Every operation, ordered by name, read from the attributes.</summary>
    internal static IReadOnlyList<BridgeOperation> All { get; } = typeof(BridgeOperations)
        .GetMethods(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)
        .Select(method => (method, attribute: method.GetCustomAttribute<LibraryOperationAttribute>()))
        .Where(pair => pair.attribute is not null)
        .Select(pair => new BridgeOperation(pair.method, pair.attribute!))
        .OrderBy(operation => operation.Name, StringComparer.Ordinal)
        .ToArray();

    internal async Task<object?> InvokeAsync(BridgeOperations target, JsonNode? parameters)
    {
        object?[] arguments;
        if (RequestType is null)
        {
            arguments = Array.Empty<object?>();
        }
        else
        {
            var request = (parameters ?? new JsonObject()).Deserialize(RequestType, BridgeJson.Read)
                ?? throw new BridgeException(BridgeErrorCodes.InvalidRequest, $"{Name} needs a params object.");
            arguments = new[] { request };
        }

        object? returned;
        try
        {
            returned = Method.Invoke(target, arguments);
        }
        catch (TargetInvocationException ex) when (ex.InnerException is not null)
        {
            System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
            throw;
        }

        if (returned is Task task)
        {
            await task.ConfigureAwait(false);
            return task.GetType().GetProperty("Result")?.GetValue(task);
        }
        return returned;
    }
}

/// <summary>Reads requests line by line and answers each one before reading the next.</summary>
internal static class BridgeHost
{
    /// <summary>JSON-RPC error code for every refusal that carries an OfficeAgent wire code.</summary>
    internal const int OfficeAgentErrorCode = -32000;

    internal static async Task<int> RunAsync(Stream input, Stream output, CancellationToken cancellationToken = default, bool legacy = false)
    {
        var writer = new BridgeWriter(output);
        using var operations = new BridgeOperations(writer, legacy);
        var byName = BridgeContract.Operations(legacy).ToDictionary(operation => operation.Name, StringComparer.Ordinal);
        using var reader = new StreamReader(input, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));

        while (await reader.ReadLineAsync(cancellationToken).ConfigureAwait(false) is { } line)
        {
            if (string.IsNullOrWhiteSpace(line)) continue;
            var response = await AnswerAsync(line, byName, operations).ConfigureAwait(false);
            if (response is not null) writer.Send(response);
        }

        operations.Dispose();
        return 0;
    }

    private static async Task<JsonObject?> AnswerAsync(
        string line, IReadOnlyDictionary<string, BridgeOperation> byName, BridgeOperations operations)
    {
        JsonObject request;
        try
        {
            request = JsonNode.Parse(line) as JsonObject
                ?? throw new JsonException("A request must be a JSON object.");
        }
        catch (JsonException ex)
        {
            return Error(null, -32700, OfficeAgent.Abstractions.ToolErrorCodes.InvalidJson, $"The request is not valid JSON: {ex.Message}", null);
        }

        var id = request["id"]?.DeepClone();
        var isNotification = !request.ContainsKey("id");
        var method = request["method"] is JsonValue value && value.TryGetValue<string>(out var name) ? name : null;
        if (method is null)
            return isNotification ? null : Error(id, -32600, BridgeErrorCodes.InvalidRequest, "The request has no method.", null);

        if (!byName.TryGetValue(method, out var operation))
        {
            return isNotification ? null : Error(id, -32601, BridgeErrorCodes.UnknownOperation,
                $"'{method}' is not an operation. Known operations: {string.Join(", ", byName.Keys)}.", null);
        }

        try
        {
            var result = await operation.InvokeAsync(operations, request["params"]).ConfigureAwait(false);
            if (isNotification) return null;
            return new JsonObject
            {
                ["id"] = id,
                ["result"] = result is null
                    ? new JsonObject()
                    : JsonSerializer.SerializeToNode(result, result.GetType(), BridgeJson.Write)
            };
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            var (code, message, details) = BridgeErrors.Classify(ex);
            var rpcCode = code == OfficeAgent.Abstractions.ToolErrorCodes.InvalidJson ? -32602 : OfficeAgentErrorCode;
            return isNotification ? null : Error(id, rpcCode, code, message, details);
        }
    }

    private static JsonObject Error(JsonNode? id, int rpcCode, string code, string message, JsonNode? details) =>
        new()
        {
            ["id"] = id,
            ["error"] = new JsonObject
            {
                ["code"] = rpcCode,
                ["message"] = message,
                ["data"] = new JsonObject { ["code"] = code, ["details"] = details }
            }
        };
}
