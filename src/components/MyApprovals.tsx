// File: src/components/WhoApproved.tsx
import { useEffect, useMemo, useState } from "react";
import type { IPublicClientApplication, SilentRequest } from "@azure/msal-browser";

type LatestItem = {
  Id: number;
  Title?: string;
  Status: "Approved" | "Rejected" | string;
  Comments?: string;
  Created?: string;
  Approvedby?: { Title?: string; EMail?: string };
};

export default function WhoApproved({ instance }: { instance: IPublicClientApplication }) {
  const [items, setItems] = useState<LatestItem[]>([]);
  const [loading, setLoading] = useState(true);
  const [err, setErr] = useState<string | null>(null);

  const tenantName = import.meta.env.VITE_TENANT_NAME || "emionline";
  const siteRelativeUrl = import.meta.env.VITE_SP_SITE_RELATIVE_URL || "/sites/ITSite";
  const listTitle = import.meta.env.VITE_SP_LIST_TITLE || "Go LiveContent Approved list";
  const spSite = `https://${tenantName}.sharepoint.com${siteRelativeUrl}`;
  const scopes = useMemo(() => [`https://${tenantName}.sharepoint.com/.default`], [tenantName]);

  async function getToken(): Promise<string> {
    const account = instance.getAllAccounts()[0] ?? null;
    try {
      const res = await instance.acquireTokenSilent({ scopes, account } as SilentRequest);
      return res.accessToken;
    } catch {
      await instance.acquireTokenRedirect({ scopes, account });
      return new Promise<string>(() => {}); // redirect occurs
    }
  }

  async function getListIdByTitle(accessToken: string): Promise<string> {
    const url = `${spSite}/_api/web/lists?$select=Id,Title`;
    const r = await fetch(url, {
      headers: { Authorization: `Bearer ${accessToken}`, Accept: "application/json;odata=nometadata" },
    });
    if (!r.ok) throw new Error(`List discovery failed ${r.status}`);
    const data = await r.json();
    const exact = (data.value as any[]).find((l) => l.Title === listTitle);
    if (exact) return exact.Id;
    const relaxed = (data.value as any[]).find(
      (l) => String(l.Title).trim().toLowerCase() === listTitle.trim().toLowerCase()
    );
    if (relaxed) return relaxed.Id;
    throw new Error(`List titled "${listTitle}" was not found.`);
  }

  async function fetchLatestByListId(accessToken: string, listId: string, top = 10): Promise<LatestItem[]> {
    const url =
      `${spSite}/_api/web/lists(guid'${listId}')/items` +
      `?$select=Id,Title,Status,Comments,Created,Approvedby/Title,Approvedby/EMail` + // <-- PageUrl removed
      `&$expand=Approvedby` +
      `&$orderby=Created desc&$top=${top}`;

    const r = await fetch(url, {
      headers: { Authorization: `Bearer ${accessToken}`, Accept: "application/json;odata=nometadata" },
    });
    if (!r.ok) {
      const t = await r.text().catch(() => "");
      throw new Error(`Fetch latest failed ${r.status} ${t}`);
    }
    const data = await r.json();
    return data.value as LatestItem[];
  }

  useEffect(() => {
    let mounted = true;
    (async () => {
      try {
        const token = await getToken();
        const listId = await getListIdByTitle(token);
        const latest = await fetchLatestByListId(token, listId, 10);
        if (mounted) setItems(latest);
      } catch (e: any) {
        if (mounted) setErr(e?.message || String(e));
      } finally {
        if (mounted) setLoading(false);
      }
    })();
    return () => { mounted = false; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [instance, scopes.join("|"), spSite, listTitle]);

  if (loading) return <div className="p-4 text-sm" style={{ color: "var(--text-secondary)" }}>Loading recent approvals…</div>;
  if (err) return <div className="p-4 text-sm" style={{ color: "var(--error)" }}>Error: {err}</div>;

  return (
    <div className="bg-white p-6 rounded-2xl shadow grid gap-4">
      <div>
        
        <p className="text-sm" style={{ color: "var(--text-secondary)" }}>
          Latest decisions across <strong>{listTitle}</strong>
        </p>
      </div>

      {items.length === 0 ? (
        <div className="text-sm" style={{ color: "var(--text-secondary)" }}>No activity yet.</div>
      ) : (
        <ul className="grid gap-3">
          {items.map((it) => {
            const name = it.Approvedby?.Title || "—";
            const email = it.Approvedby?.EMail;
            const initial = name?.[0]?.toUpperCase?.() || "U";
            const when = it.Created ? new Date(it.Created).toLocaleString() : "";
            const statusClass =
              it.Status === "Approved"
                ? "bg-green-50 text-green-700 border border-green-200"
                : "bg-red-50 text-red-700 border border-red-200";

            return (
              <li key={it.Id} className="border rounded-xl p-3 hover:shadow-sm transition-shadow">
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                  <div
                    style={{
                      width: 34, height: 34, borderRadius: "50%",
                      background: it.Status === "Approved"
                        ? "linear-gradient(135deg, #34a853, #1e8e3e)"
                        : "linear-gradient(135deg, #ea4335, #d93025)",
                      color: "#fff", fontWeight: 700, display: "grid", placeItems: "center", flexShrink: 0,
                    }}
                    title={name}
                  >
                    {initial}
                  </div>

                  <div style={{ flex: 1 }}>
                    <div style={{ display: "flex", justifyContent: "space-between", gap: 8 }}>
                      <div style={{ fontWeight: 600 }}>
                        {name} {email ? <span style={{ color: "var(--text-secondary)", fontWeight: 400 }}>({email})</span> : null}
                      </div>
                      <span className={`text-xs px-2 py-1 rounded-full ${statusClass}`}>{it.Status}</span>
                    </div>
                    <div className="text-sm" style={{ marginTop: 2 }}>
                      {it.Title || <span style={{ color: "var(--text-secondary)" }}>No title</span>}
                    </div>
                    <div className="text-xs" style={{ color: "var(--text-secondary)", marginTop: 2 }}>
                      {when}
                    </div>
                    {it.Comments && <div className="text-sm" style={{ marginTop: 4 }}>{it.Comments}</div>}
                  </div>
                </div>
              </li>
            );
          })}
        </ul>
      )}
    </div>
  );
}
