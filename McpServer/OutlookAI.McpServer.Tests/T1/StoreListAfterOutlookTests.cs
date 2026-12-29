using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The mailboxes Outlook lists are kept for five minutes, and the Outlook that comes after this one can run with another
/// profile. The gateway said that Outlook had gone and nobody listened, so that for those minutes a tool looked for a mail in
/// mailboxes that were not there any more, and knew nothing of the ones that were.
/// </summary>
public sealed class StoreListAfterOutlookTests
{
    [Fact]
    public async Task TheMailboxesAreAskedForAgain_OnceOutlookHasGone()
    {
        int asked = 0;
        DirectGateway gateway = new(ForwardingSession.Create(Answer, defaultsForTheRest: true));
        using MailService service = new(gateway);
        Move();
        Assert.Equal(1, asked);
        Move();
        Assert.Equal(1, asked);

        gateway.SayOutlookIsGone();

        // Not on the thread that says it, so not at once.
        using CancellationTokenSource tooLong = new(TimeSpan.FromSeconds(30));
        while (asked == 1)
        {
            await Task.Delay(20, tooLong.Token);
            Move();
        }

        Move();
        Assert.Equal(2, asked);

        void Move() => _ = service.MoveMail(new[] { new string('A', 96) }, TestFolders.FolderId("Work", "Archive"));

        object? Answer(MethodInfo method, object?[]? args)
        {
            switch (method.Name)
            {
                case nameof(IOutlookSession.GetStoreDetails):
                    asked++;
                    return TestFolders.WithRoots(Array.Empty<ComStoreDetail>());
                case nameof(IOutlookSession.TryDescribeFolder):
                    return TestFolders.Describe(args);
                case nameof(IOutlookSession.TryMoveItemToFolder):
                    // Not in the mailbox Outlook opens by itself, so the others are asked for.
                    args![3] = "ItemNotFound";
                    return null;
                default:
                    return null;
            }
        }
    }
}
