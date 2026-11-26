# agent-platform

Python version of PortalGNLAB for the company AGENT platform (https://agent.bujeon.com).
The server runs Python 3.13 only, so features are ported here one by one from
`PortalGNLAB.Web` (.NET). The .NET app stays the working version until a feature here
has passed its comparison tests.

- `PortalGNLab/` is one app folder. It is copied as-is into the department repository
  (`https://git.bujeon.com/GN_LAB.git`, folder `PortalGNLab/`). A push to that repository's
  master deploys to the server, so copy and push only after the person says "push 해".
- Server rules: https://agent.bujeon.com/ai/server.txt. Run the check script before every push:
  `curl.exe -s -o "$env:TEMP\agent_check.py" https://agent.bujeon.com/ai/agent_check.txt ; python "$env:TEMP\agent_check.py" PortalGNLab`

Ported so far: BMES Report (`/app/report/bmes`) — in progress.
