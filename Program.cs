using System.Globalization;
using System.IdentityModel.Tokens.Jwt;

//using System.IdentityModel.Tokens.Jwt;
using System.Linq;
using System.Security;
using System.Security.Claims;
using AspnetCoreMvcFull.Models;

using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Http.Features;
using Microsoft.AspNetCore.Localization;
using Microsoft.AspNetCore.Mvc.Authorization;
using Microsoft.AspNetCore.Mvc.Razor;
using Microsoft.CodeAnalysis.Options;
using Microsoft.EntityFrameworkCore;
//using Microsoft.Extensions.DependencyInjection;
using Microsoft.Identity.Web;
using Microsoft.Identity.Web.UI;
using Microsoft.IdentityModel.Tokens;

//using Microsoft.IdentityModel.Tokens;
using Microsoft.Office.Interop.Excel;
using NuGet.Versioning;
using OneEnova.BLL.Interfaces;
using OneEnova.BLL.Repository;
using OneEnova.Classes;
using OneEnova.DAL;
using OneEnova.Filters;
using OneEnova.Filters_and_Attributes;
using Serilog;
using Serilog.Context;
using static Microsoft.ApplicationInsights.MetricDimensionNames.TelemetryContext;

var builder = WebApplication.CreateBuilder(args);

// Load the logger configuration and create Logger instance
Log.Logger = new LoggerConfiguration()
    .ReadFrom.Configuration(builder.Configuration)
    .CreateLogger();

// Enable Serilog
builder.Host.UseSerilog();

// @todo: check why do we need this?
// builder.Services.AddSingleton<IHttpContextAccessor, HttpContextAccessor>();

// Add services to the container.
//builder.Services
//    .AddAuthentication(OpenIdConnectDefaults.AuthenticationScheme)
//    .AddMicrosoftIdentityWebApp(builder.Configuration.GetSection("AzureAd"));

builder.Services.AddAuthentication(options =>
{
    options.DefaultScheme = CookieAuthenticationDefaults.AuthenticationScheme;
    options.DefaultChallengeScheme = OpenIdConnectDefaults.AuthenticationScheme;
})
//.AddCookie()
.AddMicrosoftIdentityWebApp(builder.Configuration.GetSection("AzureAd"));

builder.Services.Configure<FormOptions>(options =>
{
    options.ValueCountLimit = int.MaxValue;
    options.ValueLengthLimit = int.MaxValue;
    options.KeyLengthLimit = int.MaxValue;
    options.MultipartBodyLengthLimit = long.MaxValue; // If you're dealing with file uploads
});
builder.Services.Configure<OpenIdConnectOptions>(OpenIdConnectDefaults.AuthenticationScheme,
    options =>
    {
        options.Events = new OpenIdConnectEvents
        {

            OnTicketReceived = async ctxt =>
            {
                Claim userclaim = ctxt.Principal.Claims.FirstOrDefault();
                //string user =ctxt.Principal.Claims.FirstOrDefault(c => c.Type == "preferred_username")?.Value;
                ServiceProvider prov = builder.Services.BuildServiceProvider();
                var repository = prov.GetRequiredService<IUserRepository>();

                await repository.AddUserByCaims(userclaim);

                // Invoked after the remote ticket has been received.
                // Can be used to modify the Principal before it is passed to the Cookie scheme for sign-in.
                // This example removes all 'groups' claims from the Principal (assuming the AAD app has been configured
                // with "groupMembershipClaims": "SecurityGroup"). Group memberships can be checked here and turned into
                // roles, to be persisted in the cookie.

                Console.WriteLine("After authentication" + DateTime.Now);

               
                await Task.Yield();
            },

        };
    });


builder.Services.AddDbContext<ApplicationDbContext>(
    options => options.UseSqlServer(builder.Configuration.GetConnectionString("ApplicationDBConnection")),
    ServiceLifetime.Scoped
);


builder.Services.AddDbContext<OneEnovaDbContext>(
    options => options.UseSqlServer(builder.Configuration.GetConnectionString("OneEnovaDBConnection"))
);
builder.Services.AddDbContext<DataWareHouseContext>(
    options=>options.UseSqlServer(builder.Configuration.GetConnectionString("DataWareHouseDBConnection")));

builder.Services.AddHttpContextAccessor();
builder.Services.AddScoped<ICheckUserAccess, CheckUserAccess>();
builder.Services.AddScoped<IRequestRepository, RequestRepository>();
builder.Services.AddScoped<IStatusRepository, StatusRepository>();
builder.Services.AddScoped<IBusinessTravelRepository, BusinessTravelRepository>();
builder.Services.AddScoped<ITravelDurationRepository, TravelDurationRepository>();
builder.Services.AddScoped<ITravelTypeRepository, TravelTypeRepository>();
builder.Services.AddScoped<IPreferredTimeOfArrivalRepository, PreferredTimeOfArrivalRepository>();
builder.Services.AddScoped<IUserRepository, UserRepository>();
builder.Services.AddScoped<IAssetRepository, AssetRepository>();
builder.Services.AddScoped<IAccessoryRepository, AccessoryRepository>();
builder.Services.AddScoped<IConsumableRepository, ConsumableRepository>();
builder.Services.AddScoped<IContractRepository, ContractRepository>();
builder.Services.AddScoped<ILicenseRepository, LicenseRepository>();
builder.Services.AddScoped<ISimCardRepository, SimCardRepository>();
builder.Services.AddScoped<IUserHRDetailReopsitory, UserHRDetailReopsitory>();
builder.Services.AddScoped<IDashboardRepository, DashboardRepository>();
builder.Services.AddScoped<IPermissionsRepository, PermissionsRepository>();
builder.Services.AddScoped<IRequestItemActionRepository, RequestItemActionRepository>();
//builder.Services.AddScoped<IPermissionSeeders, BusinessTravelRepository > ();
//builder.Services.AddScoped<IPermissionSeeders, TravelTypeRepository>();
builder.Services.AddScoped<IRequestItemRepository, RequestItemRepository>();
builder.Services.AddScoped<IRequestWorkFlowRepository, RequestWorkFlowRepository>();
builder.Services.AddScoped<IWorkFlowTypeRepository, WorkFlowTypeRepository>();
builder.Services.AddScoped<IGradeRepository, GradeRepository>();
builder.Services.AddScoped<ICountryRepository, CountryRepository>();
builder.Services.AddScoped<IRequestWorkFlowDetailsRepository, RequestWorkFlowDetailsRepository>();
builder.Services.AddScoped<ICommonRepository, CommonRepository>();
builder.Services.AddScoped<IMonthsOfTheYearRepository, MonthsOfTheYearRepository>();
builder.Services.AddScoped<IUserAttendanceTimeSheetsRepository, UserAttendanceTimeSheetsRepository>();
builder.Services.AddScoped<IRoleRepository, RoleRepository>();
builder.Services.AddScoped<IRolePermissionRepository, RolePermissionRepository>();
builder.Services.AddScoped<IProjectRepository, ProjectRepository>();
builder.Services.AddScoped<IEmailRepository, EmailRepository>();
builder.Services.AddScoped<IGetUserProfilePhoto, GetUserProfilePhoto>();
builder.Services.AddScoped<IRequestAttachmentRepository, RequestAttachmentRepository>();
builder.Services.AddScoped<IRequestWorkFlowAgentsRepository, RequestWorkFlowAgentsRepository>();
builder.Services.AddScoped<IRequestWorkFlowAgentDetailsRepository, RequestWorkFlowAgentDetailsRepository>();
builder.Services.AddScoped<IDepartmentRepository, DepartmentRepository>();
builder.Services.AddScoped<IBroadcastMessageGroupRepository, BroadcastMessageGroupRepository>();
builder.Services.AddScoped<IBroadcastMessageGroupUserCriteriaRepository, BroadcastMessageGroupUserCriteriaRepository>();
builder.Services.AddScoped<IIntuneRepository, IntuneRepository>();
builder.Services.AddScoped<IExchangeRateRepository, ExchangeRateRepository>();
builder.Services.AddScoped<IErrorLogRepository, ErrorLogRepository>();
builder.Services.AddScoped<IMediaLibraryRepository, MediaLibraryRepository>();
builder.Services.AddScoped<IPriorityRepository, PriorityRepository>();
builder.Services.AddScoped<IBroadcastMessageRepository, BroadcastMessageRepository>();
builder.Services.AddScoped<IDisabledUserChatRepository, DisabledUserChatRepository>();
builder.Services.AddScoped<IUploadedFileRepository, UploadedFileRepository>();
builder.Services.AddScoped<IGoodIdeaRepository, GoodIdeaRepository>();
builder.Services.AddScoped<IHseeqStarRepository, HseeqStarRepository>();
builder.Services.AddScoped<IRequestEventDetailRepository, RequestEventDetailRepository>();
builder.Services.AddScoped<IHseeqProjectsAgentsRepository, HseeqProjectsAgentsRepository>();
builder.Services.AddScoped<IHseeqObservationRequestRepository, HseeqObservationRequestRepository>();
builder.Services.AddScoped<IProjectUserRepository, ProjectUserRepository>();
builder.Services.AddScoped<IUserLoggingRepository,UserLoggingRepository>();
builder.Services.AddScoped<ISecurityIncidentSystemRepository, SecurityIncidentSystemRepository>();
builder.Services.AddScoped<IIssueLevelRepository, IssueLevelRepository>();
builder.Services.AddScoped<ISecurityIncidentSystemRepository, SecurityIncidentSystemRepository>();
builder.Services.AddScoped<ISecurityIncidentRepository, SecurityIncidentRepository>();
builder.Services.AddScoped<ISupervisorsHandoverRepository, SupervisorsHandoverRepository>();
builder.Services.AddScoped<IWishCornerAdminRepository, WishCornerAdminRepository>();
builder.Services.AddScoped<IRequestWorkFlowRoleRepository, RequestWorkFlowRoleRepository>();
builder.Services.AddScoped<IRequestWorkFlowNewRepository, RequestWorkFlowNewRepository>();
builder.Services.AddScoped<IRequestWorkFlowRoleDetailsRepository, RequestWorkFlowRoleDetailsRepository>();
builder.Services.AddScoped<IRequestWorkFlowAdditionalConditionsRepository,RequestWorkFlowAdditionalConditionsRepository>();
builder.Services.AddScoped<IWorkFlowLevelRepository, WorkFlowLevelRepository>();
builder.Services.AddScoped<DOAAccessAttribute>();
builder.Services.AddScoped<AzureBlobService>();
builder.Services.AddScoped<AzureQueueService>();
builder.Services.AddScoped<DocuSignService>();
builder.Services.AddScoped<ISiteSurveyAutomationRepository, SiteSurveyAutomationRepository>();
builder.Services.AddScoped<IHseeqRiskRatingRepository, HseeqRiskRatingRepository>();
builder.Services.AddScoped<IRequestFormRepository, RequestFormRepository>();
builder.Services.AddScoped<IServiceApplicationRepository, ServiceApplicationRepository>();
builder.Services.AddScoped<IWorkFromHomeRepository, WorkFromHomeRepository>();
builder.Services.AddScoped<PdfService>();
builder.Services.AddScoped<ISuggestionRepository, SuggestionRepository>();
builder.Services.AddScoped<IEthicsRepository, EthicsRepository>();
builder.Services.AddScoped<IEthicViolationTypeRepository, EthicViolationTypeRepository>();
builder.Services.AddScoped<IFraudRepository, FraudRepository>();
builder.Services.AddScoped<IGiftDeclarationRepository, GiftDeclarationRepository>();
builder.Services.AddScoped<IConvert64AttachmentsToBlobs, Convert64AttachmentsToBlobs>();
builder.Services.AddScoped<ILicensesCostRepository, LicensesCostRepository>();
builder.Services.AddScoped<ITrueInAccessWithSitesRepository, TrueInAccessWithSitesRepository>();
builder.Services.AddScoped<IEmployeeLocationRepository, EmployeeLocationRepository>();
builder.Services.AddScoped<INPSContactsRepository, NPSContactsRepository>();
builder.Services.AddControllersWithViews(options =>
{
    var policy = new AuthorizationPolicyBuilder()
        .RequireAuthenticatedUser()
        .Build();
    options.Filters.Add(new AuthorizeFilter(policy));
}).AddViewLocalization(LanguageViewLocationExpanderFormat.Suffix)
.AddViewOptions(options =>
{
    options.HtmlHelperOptions.ClientValidationEnabled = true;
});

// Localization folder
// builder.Services.AddLocalization(options => { options.ResourcesPath = "Resources"; });
builder.Services.AddPortableObjectLocalization(options => options.ResourcesPath = "Translations");

// Localization languages
builder.Services.Configure<RequestLocalizationOptions>(options =>
{
    var supportedLanguages = new[]
    {
        new CultureInfo("en"),
        new CultureInfo("ar")
    };
    options.DefaultRequestCulture = new RequestCulture("en");
    options.SupportedCultures = supportedLanguages;
    options.SupportedUICultures = supportedLanguages;
});

builder.Services.AddRazorPages()
    .AddMicrosoftIdentityUI();
builder.Services.AddSession();
var app = builder.Build();

// Create a service scope to get an FullContext permission instance using DI and seed the database.
//using (var scope = app.Services.CreateScope())
//{
//    var services = scope.ServiceProvider;
//    SeedData.Initialize(services);
//    var permission = services.GetRequiredService<IPermissionsRepository>();

//    PermissionSeeder permissionSeeder = new PermissionSeeder(permission);
//    await permissionSeeder.SyncPermissions();
//}

// Log any requests using Serilog
//app.UseSerilogRequestLogging();

// Configure the HTTP request pipeline.

//builder.Services.AddCors(options =>
//{
//    options.AddPolicy("AllowWebForms",
//        policy =>
//        {
//            policy.WithOrigins("https://localhost:44348")
//                  .AllowAnyHeader()
//                  .AllowAnyMethod();
//        });
//});

app.UseCors("AllowWebForms");
if (!app.Environment.IsDevelopment())
{
    app.UseExceptionHandler("/Home/Error");
    // The default HSTS value is 30 days. You may want to change this for production scenarios, see https://aka.ms/aspnetcore-hsts.
    app.UseHsts();
}

app.UseHttpsRedirection();
app.UseStaticFiles();
app.UseRouting();
//app.UseAuthentication();


app.UseSession();
app.UseMiddleware<SkipSsoMiddleware>();
app.UseAuthorization();

app.UseRequestLocalization();
app.Use(async (context, next) =>
{
    //if (context.User.Identity.IsAuthenticated)
    //{
    app.Logger.LogInformation("User Logged:" + " " + context.User.Identity.Name + "; " + "Accessed Page:" + " " + context.Request.Path);

    //}
    await next.Invoke();
});


app.MapControllerRoute(
    name: "default",
//pattern: "{controller=Dashboard}/{action=Index}/{id?}");
pattern: "{controller=ITAM}/{action=Dashboard}/{id?}");

app.MapRazorPages();

app.Run();
