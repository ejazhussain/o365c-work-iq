using Microsoft.Azure.Functions.Worker.Builder;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using WorkIQ.Rest.FunctionSample;

var builder = FunctionsApplication.CreateBuilder(args);

builder.ConfigureFunctionsWebApplication();

builder.Services.Configure<WorkIqOptions>(builder.Configuration.GetSection("WorkIq"));
builder.Services.AddHttpClient<IWorkIqClient, WorkIqClient>();
builder.Services.AddSingleton<IWorkIqTokenExchanger, WorkIqOboTokenExchanger>();

builder.Build().Run();
