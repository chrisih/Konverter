FROM mcr.microsoft.com/dotnet/sdk:11.0@sha256:2794448a07118a6eaf00f29ab5d2bf44928517ce5ff86505a63a69230374f599 AS build
WORKDIR /source
COPY global.json Directory.Packages.props ./
COPY src/Directory.Build.props src/
COPY src/Konverter.Core/Konverter.Core.csproj src/Konverter.Core/
COPY src/Konverter.Infrastructure/Konverter.Infrastructure.csproj src/Konverter.Infrastructure/
COPY src/Konverter.Web/Konverter.Web.csproj src/Konverter.Web/
COPY Konverter/Resources/Eg_All02.evt.zip Konverter/Resources/
COPY Konverter/Stream_Master.potx Konverter/Stream_Master.potx
COPY Konverter/Beamer_Master.potx Konverter/Beamer_Master.potx
COPY fonts/google/ fonts/google/
COPY licenses/ licenses/
RUN dotnet restore src/Konverter.Web/Konverter.Web.csproj
COPY src/ src/
RUN dotnet publish src/Konverter.Web/Konverter.Web.csproj -c Release --no-restore --self-contained false -o /app
RUN dotnet publish src/Konverter.RenderWorker/Konverter.RenderWorker.csproj -c Release --self-contained false -o /worker

FROM mcr.microsoft.com/dotnet/aspnet:10.0-noble@sha256:aac50ceef10391e78a899e3d2ccd00bbafa2dcb56ccf4586cbccf00edb84fc21 AS final
WORKDIR /app
RUN apt-get update && apt-get install -y --no-install-recommends fontconfig fonts-dejavu-core curl libreoffice-impress python3-uno poppler-utils && rm -rf /var/lib/apt/lists/*
RUN mkdir /data && chown $APP_UID /data
COPY --from=build /app .
COPY --from=build /worker ./worker
USER $APP_UID
ENV ASPNETCORE_HTTP_PORTS=8080
ENV Storage__DataPath=/data
ENV Rendering__WorkerPath=/app/worker/Konverter.RenderWorker.dll
EXPOSE 8080
HEALTHCHECK --interval=30s --timeout=5s --start-period=30s --retries=3 CMD curl --fail --silent http://127.0.0.1:8080/health || exit 1
ENTRYPOINT ["dotnet", "Konverter.Web.dll"]
