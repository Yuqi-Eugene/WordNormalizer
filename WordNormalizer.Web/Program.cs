using WordNormalizer.Web.Services;
using Microsoft.Extensions.Primitives;
using Microsoft.AspNetCore.Diagnostics;
using Microsoft.AspNetCore.Http.Features;

const long MaxUploadBytes = 256L * 1024L * 1024L;

var builder = WebApplication.CreateBuilder(args);
builder.Services.Configure<FormOptions>(options =>
{
    options.MultipartBodyLengthLimit = MaxUploadBytes;
    options.MultipartHeadersLengthLimit = 64 * 1024;
});
builder.WebHost.ConfigureKestrel(options =>
{
    options.Limits.MaxRequestBodySize = MaxUploadBytes;
});
builder.Services.AddSingleton<WordNormalizeService>();
builder.Services.AddHostedService<CleanupHostedService>();

var app = builder.Build();

if (app.Environment.IsDevelopment())
{
    app.UseDeveloperExceptionPage();
}
else
{
    app.UseExceptionHandler(errorApp =>
    {
        errorApp.Run(async context =>
        {
            var ex = context.Features.Get<IExceptionHandlerFeature>()?.Error;
            var logger = context.RequestServices.GetRequiredService<ILoggerFactory>().CreateLogger("GlobalException");
            if (ex is not null)
            {
                logger.LogError(ex, "Unhandled exception. TraceId: {TraceId}", context.TraceIdentifier);
            }

            context.Response.StatusCode = StatusCodes.Status500InternalServerError;
            context.Response.ContentType = "application/json; charset=utf-8";
            await context.Response.WriteAsJsonAsync(new
            {
                error = "服务器内部错误，请稍后重试。",
                traceId = context.TraceIdentifier
            });
        });
    });
}

app.UseDefaultFiles();
app.UseStaticFiles();

app.MapPost("/api/normalize", async (HttpRequest request, WordNormalizeService service, CancellationToken ct) =>
{
    if (!request.HasFormContentType)
    {
        return Results.BadRequest(new { error = "请求必须是 multipart/form-data。" });
    }

    var form = await request.ReadFormAsync(ct);
    var file = form.Files["file"];
    if (file is null || file.Length == 0)
    {
        return Results.BadRequest(new { error = "请上传 .doc/.docx/.xls/.xlsx 文件。" });
    }

    var options = new NormalizeOptions
    {
        ReplaceEnglishPunctuation = ParseBool(form["replaceEnglishPunctuation"], defaultValue: true),
        PunctuationFont = EmptyToNull(form["punctuationFont"]) ?? "auto",
        NumberFont = EmptyToNull(form["numberFont"]) ?? "Times New Roman",
        EnglishFont = EmptyToNull(form["englishFont"]) ?? "Times New Roman",
        OfficialDocumentFormat = ParseBool(form["officialDocumentFormat"], defaultValue: false),
    };

    if (options.PunctuationFont.Equals("none", StringComparison.OrdinalIgnoreCase))
    {
        options.PunctuationFont = null;
    }
    if (options.NumberFont.Equals("none", StringComparison.OrdinalIgnoreCase))
    {
        options.NumberFont = null;
    }
    if (options.EnglishFont.Equals("none", StringComparison.OrdinalIgnoreCase))
    {
        options.EnglishFont = null;
    }

    await using var fileStream = file.OpenReadStream();
    var result = await service.NormalizeAsync(fileStream, file.FileName, options, ct);

    return Results.Ok(new
    {
        id = result.Id,
        outputFileName = result.OutputFileName,
        downloadUrl = $"/api/files/{result.Id}",
        log = result.Log
    });
});

app.MapGet("/api/files/{id}", (string id, WordNormalizeService service) =>
{
    var file = service.GetResultFile(id);
    if (file is null)
    {
        return Results.NotFound(new { error = "文件不存在或已过期。" });
    }

    return Results.File(
        file.OutputPath,
        file.ContentType,
        file.OutputFileName);
});

app.MapGet("/api/health", () => Results.Ok(new { status = "ok", utc = DateTimeOffset.UtcNow }));

app.Run();

static bool ParseBool(StringValues value, bool defaultValue)
{
    var raw = value.ToString();
    return bool.TryParse(raw, out var parsed) ? parsed : defaultValue;
}

static string? EmptyToNull(StringValues value)
{
    var raw = value.ToString();
    return string.IsNullOrWhiteSpace(raw) ? null : raw.Trim();
}
