// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Nobody looks at a tooltip as a window. So the mail server's count of the windows a user can see, and the live tests'
/// count, leave out a tooltip and its shadow, which <see cref="NativeWindows.IsTooltipOrItsShadow"/> knows by their
/// class.
/// </summary>
public sealed class NativeWindowsTooltipTests
{
    [Theory]
    // The tooltip of Windows' comctl32, which Outlook's own tooltips are.
    [InlineData("tooltips_class32")]
    // The shadow Windows draws under it.
    [InlineData("SysShadow")]
    // Windows compares class names without case.
    [InlineData("TOOLTIPS_CLASS32")]
    [InlineData("sysshadow")]
    // A WinForms tooltip, as in the add-in's pane and settings, read under .NET Framework 4.8. The part after
    // "tooltips_class32." differs per process.
    [InlineData("WindowsForms10.tooltips_class32.app.0.1055771_r10_ad1")]
    public void TooltipsAndTheirShadowsAreKnownByTheirClass(string className)
    {
        Assert.True(NativeWindows.IsTooltipOrItsShadow(className));
    }

    [Theory]
    // Outlook's Explorer and Inspector, a compose window among them.
    [InlineData("rctrl_renwnd32")]
    // A WinForms window that is no tooltip, from the same process as the tooltip above.
    [InlineData("WindowsForms10.Window.8.app.0.1055771_r10_ad1")]
    // A menu, which a person does look at.
    [InlineData("#32768")]
    // Near misses: the class names are matched whole, and the WinForms one up to its dot.
    [InlineData("tooltips_class32x")]
    [InlineData("WindowsForms10.tooltips_class32")]
    [InlineData("SysShadowX")]
    // A class that could not be read.
    [InlineData("")]
    [InlineData(null)]
    public void OtherClassesAreNoTooltip(string? className)
    {
        Assert.False(NativeWindows.IsTooltipOrItsShadow(className));
    }
}
