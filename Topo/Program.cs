using Topo;
using Topo.Services;
using Microsoft.AspNetCore.Components.Web;
using Microsoft.AspNetCore.Components.WebAssembly.Hosting;
using Microsoft.AspNetCore.Components;
using System.Globalization;
using Blazored.LocalStorage;
using Syncfusion.Blazor;

var builder = WebAssemblyHostBuilder.CreateDefault(args);
builder.RootComponents.Add<App>("#app");
builder.RootComponents.Add<HeadOutlet>("head::after");

builder.Services.AddScoped(sp => new HttpClient { BaseAddress = new Uri(builder.HostEnvironment.BaseAddress) });
builder.Services.AddSingleton<StorageService>();
builder.Services.AddScoped<ITerrainAPIService, TerrainAPIService>();
builder.Services.AddScoped<IMembersService, MembersService>();
builder.Services.AddScoped<ILoginService, LoginService>();
builder.Services.AddScoped<IReportService, ReportService>();
builder.Services.AddScoped<IProgramService, ProgramService>();
builder.Services.AddScoped<IOASService, OASService>();
builder.Services.AddScoped<ISIAService, SIAService>();
builder.Services.AddScoped<ISiaProgressService, SiaProgressService>();
builder.Services.AddScoped<IReadyToSubmitService, ReadyToSubmitService>();
builder.Services.AddScoped<IMilestoneService, MilestoneService>();
builder.Services.AddScoped<ILogbookService, LogbookService>();
builder.Services.AddScoped<IWallchartService, WallchartService>();
builder.Services.AddScoped<IAdditionalAwardService, AdditionalAwardService>();
builder.Services.AddScoped<IApprovalsService, ApprovalsService>();
builder.Services.AddScoped<IProgressService, ProgressService>();
builder.Services.AddScoped<IHistoryService, HistoryService>();
builder.Services.AddScoped<IUnitReportService, UnitReportService>();
builder.Services.AddScoped<ISectionReportService, SectionReportService>();

builder.Services.AddScoped<SpinnerService>();
builder.Services.AddScoped<DisplaySpinnerAutomaticallyHttpMessageHandler>();
builder.Services.AddScoped(s =>
{
    var accessTokenHandler = s.GetRequiredService<DisplaySpinnerAutomaticallyHttpMessageHandler>();
    accessTokenHandler.InnerHandler = new HttpClientHandler();
    var uriHelper = s.GetRequiredService<NavigationManager>();
    return new HttpClient(accessTokenHandler)
    {
        BaseAddress = new Uri(uriHelper.BaseUri)
    };
});

// The browser's console only gets a crash (Critical), which is also what brings up the "An unhandled error has occurred" bar. Everything else is left
// out of it, as it can hold what Terrain answered. Topo's own log (Enable Logging) has the usual levels.
builder.Logging.AddFilter((provider, category, level) =>
    level >= (provider == typeof(TopoLoggerProvider).FullName ? LogLevel.Information : LogLevel.Critical));
builder.Services.AddSingleton<LogQueueService>();
builder.Services.AddSingleton<ILoggerProvider, TopoLoggerProvider>();

builder.Services.AddBlazoredLocalStorage();
builder.Services.AddSyncfusionBlazor();
#if DEBUG
Syncfusion.Licensing.SyncfusionLicenseProvider.RegisterLicense(Environment.GetEnvironmentVariable("SyncfusionLicense"));
#else
Syncfusion.Licensing.SyncfusionLicenseProvider.RegisterLicense("__SYNCFUSION-KEY__");
#endif

CultureInfo cultureInfo = new CultureInfo("en-AU");
CultureInfo.DefaultThreadCurrentCulture = cultureInfo;
CultureInfo.DefaultThreadCurrentUICulture = cultureInfo;


await builder.Build().RunAsync();
