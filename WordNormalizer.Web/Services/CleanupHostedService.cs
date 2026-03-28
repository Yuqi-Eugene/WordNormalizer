namespace WordNormalizer.Web.Services;

public sealed class CleanupHostedService : BackgroundService
{
    private readonly WordNormalizeService _service;
    private readonly ILogger<CleanupHostedService> _logger;

    public CleanupHostedService(WordNormalizeService service, ILogger<CleanupHostedService> logger)
    {
        _service = service;
        _logger = logger;
    }

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        using var timer = new PeriodicTimer(TimeSpan.FromHours(1));
        while (!stoppingToken.IsCancellationRequested)
        {
            try
            {
                _service.CleanupExpiredFiles();
            }
            catch (Exception ex)
            {
                _logger.LogWarning(ex, "Cleanup cycle failed.");
            }

            try
            {
                await timer.WaitForNextTickAsync(stoppingToken);
            }
            catch (OperationCanceledException)
            {
                break;
            }
        }
    }
}

