import { initializeApp } from 'firebase/app';
import {
  getAuth,
  signInWithPopup,
  signInWithRedirect,
  getRedirectResult,
  GoogleAuthProvider,
  onAuthStateChanged,
  User,
} from 'firebase/auth';
import { doc, getDocFromServer, getFirestore } from 'firebase/firestore';
import firebaseConfig from '../../firebase-applet-config.json';

export const SCOPES = ['https://www.googleapis.com/auth/spreadsheets'];

export const app = initializeApp(firebaseConfig);
export const db = getFirestore(app, firebaseConfig.firestoreDatabaseId);
export const auth = getAuth(app);

// Startup Firestore connectivity verification per Firebase integration guidelines
async function testConnection() {
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
  } catch (error) {
    if (error instanceof Error && error.message.includes('the client is offline')) {
      console.error('Please check your Firebase configuration.');
    }
  }
}
void testConnection();

const provider = new GoogleAuthProvider();
SCOPES.forEach((scope) => provider.addScope(scope));
provider.setCustomParameters({ prompt: 'select_account' });

// In-memory access token cache ONLY (never stored in localStorage/sessionStorage)
let isSigningIn = false;
let cachedAccessToken: string | null = null;

export const initAuth = (
  onAuthSuccess?: (user: User, token: string) => void,
  onAuthFailure?: () => void
) => {
  let active = true;
  let unsubscribeAuth: (() => void) | null = null;

  // Check if returning from a redirect sign-in flow (e.g., mobile/strict popup blocker on Vercel)
  getRedirectResult(auth)
    .then((redirectResult) => {
      if (!active) return;
      if (redirectResult) {
        const credential = GoogleAuthProvider.credentialFromResult(redirectResult);
        if (credential?.accessToken) {
          cachedAccessToken = credential.accessToken;
        }
      }
    })
    .catch(() => {
      // Non-fatal: continue normal auth listener
    })
    .finally(() => {
      if (!active) return;
      unsubscribeAuth = onAuthStateChanged(auth, async (user: User | null) => {
        if (user) {
          if (cachedAccessToken) {
            if (onAuthSuccess) onAuthSuccess(user, cachedAccessToken);
          } else if (!isSigningIn) {
            cachedAccessToken = null;
            if (onAuthFailure) onAuthFailure();
          }
        } else {
          cachedAccessToken = null;
          if (onAuthFailure) onAuthFailure();
        }
      });
    });

  return () => {
    active = false;
    if (unsubscribeAuth) unsubscribeAuth();
  };
};

function getFirebaseErrorCode(error: unknown): string {
  if (typeof error === 'object' && error !== null && 'code' in error) {
    return String((error as { code?: unknown }).code || '');
  }
  return '';
}

function isPopupCancelled(error: unknown): boolean {
  const code = getFirebaseErrorCode(error);
  return code === 'auth/popup-closed-by-user' || code === 'auth/cancelled-popup-request';
}

export function formatFirebaseAuthErrorKm(error: unknown): string {
  const code = getFirebaseErrorCode(error);
  const host = typeof window !== 'undefined' ? window.location.hostname : '';
  const projectId = firebaseConfig.projectId || '';

  if (code === 'auth/unauthorized-domain') {
    return `ដែន (Domain) «${host || 'នេះ'}» មិនទាន់ត្រូវបានអនុញ្ញាតក្នុង Firebase Authentication ទេ។ សូមចូល Firebase Console (${projectId}) → Authentication → Settings → Authorized domains → បន្ថែម «${host}» រួចសាកល្បងចូលម្តងទៀត។`;
  }
  if (code === 'auth/popup-blocked') {
    return 'កម្មវិធីរុករកបានរារាំងផ្ទាំង Pop-up ចូលគណនី Google។ សូមអនុញ្ញាត Pop-up រួចព្យាយាមម្តងទៀត។';
  }
  if (code === 'auth/network-request-failed') {
    return 'មិនអាចភ្ជាប់អ៊ីនធឺណិតទៅកាន់ Google/Firebase បានទេ។ សូមពិនិត្យការភ្ជាប់អ៊ីនធឺណិត រួចព្យាយាមម្តងទៀត។';
  }
  if (code === 'auth/operation-not-allowed') {
    return 'ការចូលដោយគណនី Google មិនទាន់ត្រូវបានបើកក្នុង Firebase Authentication ទេ។';
  }
  if (error instanceof Error && error.message) {
    return code ? `${error.message} (${code})` : error.message;
  }
  return 'ការចូលគណនីត្រូវបានបោះបង់ ឬមានបញ្ហា។ សូមអនុញ្ញាតផ្ទាំង Pop-up រួចព្យាយាមម្តងទៀត។';
}

export const googleSignIn = async (): Promise<{ user: User; accessToken: string } | null> => {
  try {
    isSigningIn = true;
    const result = await signInWithPopup(auth, provider);
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error('មិនអាចទទួលបានសិទ្ធិចូលប្រើ Google Sheets បានទេ។ សូមព្យាយាមម្តងទៀត។');
    }

    cachedAccessToken = credential.accessToken;
    return { user: result.user, accessToken: cachedAccessToken };
  } catch (error) {
    if (isPopupCancelled(error)) {
      return null;
    }
    // If browser blocks popups on standalone Vercel domain, automatically use full-page redirect
    const code = getFirebaseErrorCode(error);
    const isEmbeddedIframe = typeof window !== 'undefined' && window.self !== window.top;
    if (code === 'auth/popup-blocked' && !isEmbeddedIframe) {
      await signInWithRedirect(auth, provider);
      return null;
    }
    throw new Error(formatFirebaseAuthErrorKm(error));
  } finally {
    isSigningIn = false;
  }
};

export const reauthorizeGoogleSheets = async (): Promise<{
  user: User;
  accessToken: string;
} | null> => {
  try {
    isSigningIn = true;
    const consentProvider = new GoogleAuthProvider();
    SCOPES.forEach((scope) => consentProvider.addScope(scope));
    consentProvider.setCustomParameters({ prompt: 'consent select_account' });

    const result = await signInWithPopup(auth, consentProvider);
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error('មិនអាចទទួលបានសិទ្ធិ Google Sheets ថ្មីបានទេ។ សូមធីកប្រអប់សិទ្ធិ Google Sheets រួចសាកម្តងទៀត។');
    }

    cachedAccessToken = credential.accessToken;
    return { user: result.user, accessToken: cachedAccessToken };
  } catch (error) {
    if (isPopupCancelled(error)) {
      return null;
    }
    throw new Error(formatFirebaseAuthErrorKm(error));
  } finally {
    isSigningIn = false;
  }
};

export const getAccessToken = async (): Promise<string | null> => {
  return cachedAccessToken;
};

export const clearCachedToken = () => {
  cachedAccessToken = null;
};

export const logout = async () => {
  await auth.signOut();
  cachedAccessToken = null;
};
