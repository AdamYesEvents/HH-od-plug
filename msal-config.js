const PROD_HOST = 'adamyesevents.github.io';
const PROD_URI = 'https://adamyesevents.github.io/HH-od-plug/';
const DEV_URI = 'http://localhost:3000/';

const msalConfig = {
  auth: {
    clientId: 'af3baaa3-8a90-41b5-9628-d35686f79ed6',
    authority: 'https://login.microsoftonline.com/3f003cd9-904a-4304-b0c1-60f4552277e3',
    redirectUri: location.hostname === PROD_HOST ? PROD_URI : DEV_URI,
  },
  cache: {
    cacheLocation: 'sessionStorage',
    storeAuthStateInCookie: false,
  },
};

const loginRequest = {
  scopes: ['Files.ReadWrite.All', 'Sites.ReadWrite.All', 'User.Read'],
};

const graphBase = 'https://graph.microsoft.com/v1.0';
// Path-based site + default-drive addressing (no drive-id bootstrap).
const graphDriveRootBase = '/sites/yeseventsltd.sharepoint.com:/sites/YesEventsLtd:/drive/root:';
