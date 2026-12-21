// Sign-in return page (registered as redirect URI in Microsoft Entra).
// Hands the result to the main window (popup/silent) or back to the app (redirect).
import { broadcastResponseToMainFrame } from '@azure/msal-browser/redirect-bridge';

broadcastResponseToMainFrame().catch((e) => {
  document.body.textContent = 'Aanmelden mislukt: ' + (e.message || e);
});
