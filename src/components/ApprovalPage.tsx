// File: src/components/ApprovalPage.tsx
import { useMemo, useRef, useState, type FC } from "react";
import type { IPublicClientApplication } from "@azure/msal-browser";
import { createApproval, updateApproval } from "../services/sharepoint";
import SignatureCanvas, { type SignatureCanvasHandle } from "./SignatureCanvas";

type Props = {
  instance: IPublicClientApplication;
  itemId?: number; // if passed, updates existing item
};

const ApprovalPage: FC<Props> = ({ instance, itemId }) => {
  const [comments, setComments] = useState("");
  const [signature, setSignature] = useState<string | null>(null);
  const [busy, setBusy] = useState<"Approved" | "Rejected" | null>(null);
  const [msg, setMsg] = useState<string | null>(null);
  const [err, setErr] = useState<string | null>(null);

  const sigRef = useRef<SignatureCanvasHandle | null>(null);
  const canSubmit = useMemo(() => busy === null, [busy]);

  function resetForm() {
    setComments("");
    setSignature(null);
    sigRef.current?.clear();
  }

  async function submit(status: "Approved" | "Rejected") {
    if (!canSubmit) return;
    setBusy(status);
    setMsg(null);
    setErr(null);
    try {
      const payload = { status, comments, signatureDataUrl: signature ?? undefined };
      if (itemId) await updateApproval(instance, itemId, payload);
      else await createApproval(instance, payload);
      setMsg(`Saved: ${status}`);
      resetForm();
    } catch (e: any) {
      console.error(e);
      setErr(`Failed to save to SharePoint (${e?.message || e}). Check permissions/list names.`);
    } finally {
      setBusy(null);
    }
  }

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
        <div>
          <h3 style={{ margin: 0 }}>Review & Sign</h3>
          <p style={{ margin: "4px 0 0", color: "var(--text-secondary)" }}>
            Approve or reject the website content. Optionally add a comment and your signature.
          </p>
        </div>
        <a
          className="btn btn-outline"
          href="https://emi-zh7j.vercel.app/"
          target="_blank"
          rel="noreferrer"
          title="Open new emi website"
        >
          New emi Website
        </a>
      </div>

      {msg && (
        <div className="badge" style={{ display: "inline-block", background: "#e6f4ea", color: "#1e8e3e", borderColor: "#bae7c4", marginBottom: 12, fontWeight: 600 }}>
          {msg}
        </div>
      )}
      {err && (
        <div className="badge" style={{ display: "inline-block", background: "#fdecec", color: "#d93025", borderColor: "#f5b5b1", marginBottom: 12, fontWeight: 600 }}>
          {err}
        </div>
      )}

      <div className="field">
        <label>Comment (optional)</label>
        <textarea
          className="textarea"
          rows={5}
          value={comments}
          onChange={(e) => setComments(e.target.value)}
          placeholder="Add a note for the record…"
          style={{ lineHeight: 1.5 }}
        />
        <div style={{ fontSize: 12, color: "var(--text-secondary)" }}>
          Tip: Explain any required changes when rejecting, or reference what you reviewed when approving.
        </div>
      </div>

      <div className="field">
        <label>
          Signature (optional) <span className="badge">use mouse or touch</span>
        </label>
        <div className="card" style={{ boxShadow: "var(--shadow-1)" }}>
          <div className="card-body" style={{ padding: 12 }}>
            <SignatureCanvas ref={sigRef} onChange={setSignature} height={180} />
          </div>
        </div>
        {signature && (
          <div style={{ fontSize: 12, color: "var(--text-secondary)" }}>
            Signature captured; will be uploaded as <code>signature.png</code>.
          </div>
        )}
      </div>

      <div style={{ display: "flex", gap: 12, flexWrap: "wrap", marginTop: 10 }}>
        <button className="btn btn-approve" onClick={() => submit("Approved")} disabled={!canSubmit}>
          {busy === "Approved" ? "Saving…" : "Approve"}
        </button>
        <button className="btn btn-reject" onClick={() => submit("Rejected")} disabled={!canSubmit}>
          {busy === "Rejected" ? "Saving…" : "Reject"}
        </button>
      </div>
    </div>
  );
};

export default ApprovalPage;
