using Konverter.Core.Rendering;

namespace Konverter.Web.Accounts;

public sealed class RenderJobWorkspace(PlanWorkspace authentication, IRenderJobStore store)
{
    public async Task<IReadOnlyList<RenderJob>> ListAsync(Guid planId)
    { await authentication.RequireUserAsync(); return await store.ListAsync(planId); }
    public async Task<RenderJob> EnqueueAsync(Guid planId, long revision) =>
        await store.EnqueueAsync(planId, revision, await authentication.RequireUserAsync());
    public async Task<bool> CancelAsync(Guid id)
    { await authentication.RequireUserAsync(); return await store.CancelAsync(id); }
}
