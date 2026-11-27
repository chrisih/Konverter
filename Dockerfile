FROM mcr.microsoft.com/dotnet/sdk:10.0.404-noble@sha256:8c6edfb26c85153f236d26efebd9ad349aec403583f343f201ee67838b23658d AS build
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
RUN dotnet restore src/Konverter.Web/Konverter.Web.csproj
COPY src/ src/
RUN dotnet publish src/Konverter.Web/Konverter.Web.csproj -c Release --no-restore --self-contained false -o /app
RUN dotnet publish src/Konverter.RenderWorker/Konverter.RenderWorker.csproj -c Release --self-contained false -o /worker

FROM mcr.microsoft.com/dotnet/aspnet:10.0-noble@sha256:aac50ceef10391e78a899e3d2ccd00bbafa2dcb56ccf4586cbccf00edb84fc21 AS final
WORKDIR /app
RUN apt-get update && apt-get install -y --no-install-recommends fontconfig fonts-dejavu-core && rm -rf /var/lib/apt/lists/*
RUN mkdir /data && chown $APP_UID /data
COPY --from=build /app .
COPY --from=build /worker ./worker
USER $APP_UID
ENV ASPNETCORE_HTTP_PORTS=8080
ENV Storage__DataPath=/data
ENV Rendering__WorkerPath=/app/worker/Konverter.RenderWorker.dll
EXPOSE 8080
ENTRYPOINT ["dotnet", "Konverter.Web.dll"]
