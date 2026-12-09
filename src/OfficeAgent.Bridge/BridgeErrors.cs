using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using OfficeAgent.Abstractions;

namespace OfficeAgent.Bridge;

/// <summary>Turns an exception into the wire code, message and details a client acts on.</summary>
internal static class BridgeErrors
{
    internal static (string Code, string Message, JsonNode? Details) Classify(Exception ex) => ex switch
    {
        BridgeException bridge => (bridge.Code, bridge.Message, bridge.Details),
        OperationCanceledException => (ToolErrorCodes.Cancelled, "The operation was cancelled before anything was written.", null),
        RegexMatchTimeoutException => (ToolErrorCodes.RegexTimeout, "The pattern took too long to match; simplify it.", null),
        OpenXmlIngestionLimitException limit => (OpenXmlIngestionLimitException.Code, limit.Message, null),
        OpenXmlPackageRejectedException rejected => (OpenXmlPackageRejectedException.Code, rejected.Message, null),
        EncryptedDocumentException encrypted => (EncryptedDocumentException.Code, encrypted.Message, null),
        MacroEnabledDocumentException macro => (MacroEnabledDocumentException.Code, macro.Message, null),
        JsonException json => (ToolErrorCodes.InvalidJson, json.Message, null),
        FileNotFoundException or DirectoryNotFoundException => (ToolErrorCodes.NotFound, ex.Message, null),
        UnauthorizedAccessException => (ToolErrorCodes.AccessDenied, ex.Message, null),
        IOException => (ToolErrorCodes.IOError, ex.Message, null),
        ArgumentException argument => (ToolErrorCodes.InvalidArgument, argument.Message, null),
        _ => (ToolErrorCodes.InternalError, $"An unexpected internal error occurred: {ex.GetType().Name}: {ex.Message}", null)
    };
}
