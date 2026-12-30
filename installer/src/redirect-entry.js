// Runs in the sign-in popup's redirect page: hands the result back to the installer window (same origin).
import { broadcastResponseToMainFrame } from "@azure/msal-browser/redirect-bridge";
broadcastResponseToMainFrame().catch(() => { document.body.textContent = "Sign-in could not finish. Close this window and try again."; });
