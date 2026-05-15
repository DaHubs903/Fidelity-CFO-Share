import { useAuth } from "@workspace/replit-auth-web";
import Dashboard from "./Dashboard";
import "./dashboard.css";

const ALLOWED_DOMAINS = ["guildeducation.com", "guild.com"];

function isAllowedEmail(email: string | null | undefined): boolean {
  if (!email) return false;
  const at = email.lastIndexOf("@");
  if (at === -1) return false;
  return ALLOWED_DOMAINS.includes(email.slice(at + 1).toLowerCase());
}

function AuthLogos() {
  return (
    <div className="auth-logos">
      <img src="assets/guild-logo.png" alt="Guild" />
      <div className="divider"></div>
      <img src="assets/fidelity-logo.png" alt="Fidelity Investments" />
    </div>
  );
}

function LoginScreen({ denied, onLogin }: { denied: boolean; onLogin: () => void }) {
  return (
    <div className="auth-screen">
      <div className="auth-card">
        <AuthLogos />
        <div className="eyebrow">Fidelity × Guild · CFP Program Analysis</div>
        <h1>Fidelity CFP Program Dashboard</h1>
        <p>
          Internal Guild reporting on CFP enrollment, spend, and channel mix
          across the Fidelity partnership.
        </p>
        {denied ? (
          <div
            className="auth-restricted-note"
            style={{ marginBottom: 20, marginTop: 0 }}
          >
            <strong>Access denied.</strong> Your account is not authorized to
            view this dashboard. Sign in with your Guild email to continue.
          </div>
        ) : null}
        <button className="btn-primary" onClick={onLogin}>
          Sign in with Guild
        </button>
        <div className="auth-restricted-note">
          <strong>Restricted access.</strong> Available to Guild employees with
          a <code>@guildeducation.com</code> or <code>@guild.com</code> email
          address.
        </div>
      </div>
    </div>
  );
}

function RestrictedScreen({
  email,
  onLogout,
}: {
  email: string | null;
  onLogout: () => void;
}) {
  return (
    <div className="auth-screen">
      <div className="auth-card">
        <AuthLogos />
        <div className="eyebrow">Access Restricted</div>
        <h1>Guild Employees Only</h1>
        <p>
          You're signed in as <strong>{email ?? "an unknown account"}</strong>,
          which isn't a recognized Guild email.
          <br />
          <br />
          This dashboard is limited to Guild employees with a{" "}
          <code>@guildeducation.com</code> or <code>@guild.com</code> email
          address. Please sign out and try again with your Guild account.
        </p>
        <button className="btn-primary" onClick={onLogout}>
          Sign out
        </button>
      </div>
    </div>
  );
}

function App() {
  const { user, isLoading, isAuthenticated, login, logout } = useAuth();

  const denied =
    typeof window !== "undefined" &&
    new URLSearchParams(window.location.search).get("denied") === "1";

  if (isLoading) {
    return (
      <div className="auth-screen">
        <div className="auth-card">
          <AuthLogos />
          <p>Loading…</p>
        </div>
      </div>
    );
  }

  if (!isAuthenticated || !user) {
    return <LoginScreen denied={denied} onLogin={login} />;
  }

  if (!isAllowedEmail(user.email)) {
    return <RestrictedScreen email={user.email} onLogout={logout} />;
  }

  return <Dashboard />;
}

export default App;
