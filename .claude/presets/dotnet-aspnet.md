# Preset B3 — .NET / ASP.NET Core

> Copy-paste this block into the **B3** section of CLAUDE.md, then adapt.

---

### Code conventions

- Architecture: Clean Architecture (Domain → Application → Infrastructure → Presentation)
- DTOs via `record` types (C# 9+) — immutable by default
- `Result<T>` pattern for operations that may fail (no exceptions for business flow)
- Nullable reference types enabled (`#nullable enable` or in `csproj`)
- No `null` returned — use `Option<T>` or `Result<T>`
- Dependency Injection via constructor — never service locator
- MediatR handlers for commands and queries (CQRS)

### Tests

- Framework: xUnit + Moq (or NSubstitute) + FluentAssertions
- Minimum coverage: 80% (Coverlet)
- `WebApplicationFactory<T>` for integration tests
- Naming pattern: `[Subject]_[Scenario]_[Result]`
- Builders / mothers for test data creation

### Lint & Quality

- Roslyn Analyzers (`Microsoft.CodeAnalysis.NetAnalyzers`)
- StyleCop.Analyzers for style
- `<TreatWarningsAsErrors>true</TreatWarningsAsErrors>` in CI
- SonarAnalyzer.CSharp if SonarQube is available

### Commands (B4)

```bash
# Install
dotnet restore

# Test
dotnet test --collect:"XPlat Code Coverage"

# Lint / Build with warnings-as-errors
dotnet build --configuration Release /p:TreatWarningsAsErrors=true

# Format
dotnet format --verify-no-changes

# Run locally
dotnet run --project src/<Project>.Api --launch-profile Development
```

### .tool-versions (asdf)

```
dotnet-core 8.0.404
```

```bash
# Install asdf plugin (once)
asdf plugin add dotnet-core
asdf install   # reads .tool-versions
```

### Typical structure

```
src/
├── <Project>.Domain/          # Entities, value objects, interfaces
├── <Project>.Application/     # Use cases, commands, queries, DTOs
├── <Project>.Infrastructure/  # EF Core, HTTP clients, implementations
└── <Project>.Api/             # Controllers, middleware, DI configuration
tests/
├── <Project>.UnitTests/
├── <Project>.IntegrationTests/
└── <Project>.ArchitectureTests/  # ArchUnitNET — enforce layer dependencies
```

### appsettings.json baseline

```json
{
  "AllowedHosts": "*",
  "ConnectionStrings": {
    "DefaultConnection": "${DB_CONNECTION_STRING}"
  },
  "Authentication": {
    "Authority": "${OAUTH2_AUTHORITY}",
    "Audience": "${OAUTH2_AUDIENCE}"
  },
  "Logging": {
    "LogLevel": {
      "Default": "Information",
      "Microsoft.AspNetCore": "Warning"
    }
  },
  "HealthChecks": {
    "Enabled": true
  }
}
```

```json
// appsettings.Development.json
{
  "Logging": {
    "LogLevel": {
      "Default": "Debug",
      "Microsoft.AspNetCore": "Information"
    }
  }
}
```

### Program.cs baseline

```csharp
var builder = WebApplication.CreateBuilder(args);

// Structured logging (JSON in non-dev environments)
builder.Logging.ClearProviders();
builder.Host.UseSerilog((ctx, cfg) => cfg.ReadFrom.Configuration(ctx.Configuration));

// DI — register layers
builder.Services.AddApplication();       // Application layer services
builder.Services.AddInfrastructure(builder.Configuration);  // EF Core, HTTP clients

// API
builder.Services.AddControllers();
builder.Services.AddEndpointsApiExplorer();

// Auth
builder.Services.AddAuthentication().AddJwtBearer();
builder.Services.AddAuthorization();

// Observability
builder.Services.AddOpenTelemetry()
    .WithTracing(t => t.AddAspNetCoreInstrumentation().AddOtlpExporter())
    .WithMetrics(m => m.AddAspNetCoreInstrumentation().AddPrometheusExporter());

builder.Services.AddHealthChecks()
    .AddDbContextCheck<AppDbContext>();

var app = builder.Build();

app.UseHttpsRedirection();
app.UseAuthentication();
app.UseAuthorization();
app.MapControllers();
app.MapHealthChecks("/health/live");
app.MapHealthChecks("/health/ready");
app.MapPrometheusScrapingEndpoint();

app.Run();
```
