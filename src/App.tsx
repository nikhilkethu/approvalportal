// File: src/App.tsx
import { useEffect, useMemo, useState } from "react";
import { PublicClientApplication } from "@azure/msal-browser";
import type { AccountInfo } from "@azure/msal-browser";
import { msalConfig, loginRequest } from "./msalConfig";
import ApprovalPage from "./components/ApprovalPage";
import MyApprovals from "./components/MyApprovals";
import "./App.css";

export default function App() {
  const pca = useMemo(() => new PublicClientApplication(msalConfig), []);
  const [ready, setReady] = useState(false);
  const [account, setAccount] = useState<AccountInfo | null>(null);

  useEffect(() => {
    let mounted = true;
    (async () => {
      await pca.initialize();
      const res = await pca.handleRedirectPromise().catch((e) => {
        console.error("handleRedirectPromise error", e);
        return null;
      });
      const acct = res?.account ?? pca.getAllAccounts()[0] ?? null;
      if (mounted) {
        setAccount(acct);
        setReady(true);
      }
    })();
    return () => { mounted = false; };
  }, [pca]);

  const signIn = async () => { await pca.initialize(); await pca.loginRedirect(loginRequest); };
  const signOut = async () => { await pca.initialize(); await pca.logoutRedirect({ account: account ?? undefined }); };

  return (
    <div className="app-container">
      {/* Header */}
      <header className="site-header">
        <div className="header-content">
          {/* Left: brand */}
          <div className="brand-section">
            <div className="logo-wrapper">
              <img
                src="/logo.jpg"
                alt="EMI Logo"
                className="company-logo"
                onError={(e) => {
                  e.currentTarget.style.display = "none";
                  e.currentTarget.nextElementSibling?.classList.remove("hidden");
                }}
              />
              <svg className="company-logo-fallback hidden" width="48" height="48" viewBox="0 0 48 48" fill="none" xmlns="http://www.w3.org/2000/svg">
                <rect x="4" y="4" width="40" height="40" rx="8" fill="url(#logoGradient)" />
                <path d="M14 18h20M14 24h20M14 30h12" stroke="white" strokeWidth="3" strokeLinecap="round"/>
                <defs>
                  <linearGradient id="logoGradient" x1="4" y1="4" x2="44" y2="44">
                    <stop offset="0%" stopColor="#1a73e8" />
                    <stop offset="100%" stopColor="#34a853" />
                  </linearGradient>
                </defs>
              </svg>
            </div>
            <div className="brand-info">
              <h1 className="company-name">East Midlands Instrument Co. Ltd</h1>
              <p className="company-tagline">Since 1966</p>
            </div>
          </div>

          {/* Right: user + (only show Sign out here when signed in) */}
          {account && (
            <div className="user-section">
              <div className="user-avatar">
                <span>{account.name?.[0] || account.username?.[0] || "U"}</span>
              </div>
              <span className="user-name">{account.name || account.username}</span>
              <button className="btn btn-outline" onClick={signOut} disabled={!ready}>
                Sign out
              </button>
            </div>
          )}
        </div>
      </header>

      {/* Hero */}
      <section className="hero">
        <div className="hero-background">
          <div className="hero-shape shape-1"></div>
          <div className="hero-shape shape-2"></div>
          <div className="hero-shape shape-3"></div>
        </div>
      </section>

      {/* Main */}
      <main className="main-content">
        {!ready ? (
          <div className="loading-state">
            <div className="spinner"></div>
            <p className="loading-text">Loading workspace...</p>
          </div>
        ) : account ? (
          <div className="content-grid">
            <div className="main-panel">
              <div className="panel-header">
                <h3>Approval Queue</h3>
                <span className="status-badge active">Active</span>
              </div>
              <div className="panel-body">
                <ApprovalPage instance={pca} />
              </div>
            </div>

            <aside className="sidebar-panel">
              <div className="panel-card">
                <div className="panel-header">
                  <h3>Recent Decisions</h3>
                </div>
                <div className="panel-body">
                  <MyApprovals instance={pca} />
                </div>
              </div>

              </aside>
          </div>
        ) : (
           <div className="welcome-state">
            <h2 className="welcome-title">Welcome to emi Approval Portal</h2>

            <div className="rotating-text-container">
              <p className="welcome-text-static">Keeping</p>
              <div className="rotating-text-wrapper">
                <span className="rotating-text">Power</span>
                <span className="rotating-text">Water</span>
                <span className="rotating-text">Rail</span>
              </div>
              <p className="welcome-text-static">moving since 1966</p>
            </div>

            <p className="welcome-subtext">Please sign in with your organization account to continue.</p>

            {/* ⬇️ Button moved here, below the text */}
            <button
              className="btn btn-primary"
              onClick={signIn}
              disabled={!ready}
              style={{ marginTop: 16 }}
            >
              Sign in
            </button>
          </div>
        )}
      </main>

      {/* Footer */}
      <footer className="site-footer">
        <div className="footer-content">
          <div className="footer-main">
            <p>© {new Date().getFullYear()} East Midlands Instrument Co. Ltd — All rights reserved</p>
          </div>
          <div className="footer-links">
            <a href="#" className="footer-link">Privacy</a>
            <span className="footer-divider">•</span>
            <a href="#" className="footer-link">Terms</a>
            <span className="footer-divider">•</span>
            <a href="#" className="footer-link">Contact</a>
          </div>
        </div>
      </footer>
    </div>
  );
}
