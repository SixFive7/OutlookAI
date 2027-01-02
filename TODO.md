# TODO

- [ ] **GitHub Support clears the replaced commits.** The history was replaced on 2026-12-31, but GitHub still
  serves an old commit to whoever knows its ID, until Support clears it. The request is with them since 2027-01-02.
  Done when an old ID answers 404.

- [ ] **After the release: "Add to a specific project..." goes through RegisterAI once RegisterAI registers at project
  scope.** The button writes the project's `.mcp.json` itself (`McpRegistrationService.TryRegisterInProject`), and sets
  no approval there. RegisterAI 1.0.1 registers for the user alone. Done when the button calls RegisterAI, and the
  button's own code that writes the file is gone.

- [ ] **After the release: Watch for Outlook hangs for a month.** The hang of 2026-11-15 was never
  reproduced; what prevents it ships with that release (`Docs/research/outlook-start-hang-2026-11-15.md`). When
  Outlook does not open or an agent reports `OutlookUnresponsive`, read `%LOCALAPPDATA%\OutlookAI\outlook-start.log`
  on that PC: the step it stood in, how its wait to settle ended, and whether it hung before or after OutlookAI's
  first call. If it comes back, put two things to the maintainer: Outlook started in a visible window, as he does it,
  and a reproduction with a stand-in add-in on the Exchange VM. Done after a month without a hang.

- [ ] **After the release: Reset Office's grace on the Exchange VM between 2027-01-26 and 2027-01-29.** Its Office is
  not activated, and once its 30 days end, about 21:10 on 2027-01-30, Outlook there creates no item. A run then leaves
  out every test that writes, and can still pass: its first line says NARROWED BY OFFICE'S LICENCE. A reset gives 30
  days more; not earlier, because the days left are lost. It is the first of three. The steps are in the runbook,
  section 4.4a, "A re-arm", with Windows updated first in the same visit (section 4.23). With no reset left the machine
  is built anew, by the same section: about an hour and a half. After each reset the next dates go here, and the item
  stays as long as this Office does.
