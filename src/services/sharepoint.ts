import type { IPublicClientApplication, SilentRequest } from "@azure/msal-browser";

export type ApprovalPayload = {
  status: "Approved" | "Rejected";
  comments?: string;
  title?: string;
  pageUrl?: string;
  signatureDataUrl?: string; // optional; if provided we'll attach it as signature.png
};

const tenantName = import.meta.env.VITE_TENANT_NAME || "emionline";
const siteRelativeUrl = import.meta.env.VITE_SP_SITE_RELATIVE_URL || "/sites/ITSite";
const listTitle = import.meta.env.VITE_SP_LIST_TITLE || "Go LiveContent Approved list";

const spSite = `https://${tenantName}.sharepoint.com${siteRelativeUrl}`;

// ---------- Token helpers ----------

async function getSharePointToken(instance: IPublicClientApplication): Promise<string> {
  const account = instance.getAllAccounts()[0] ?? null;

  // If your tenant uses RSC, you can switch to AllSites.ReadWrite.
  const scopes = [`https://${tenantName}.sharepoint.com/.default`];

  try {
    const res = await instance.acquireTokenSilent({ scopes, account } as SilentRequest);
    return res.accessToken;
  } catch {
    await instance.acquireTokenRedirect({ scopes, account });
    return new Promise<string>(() => { /* redirected */ });
  }
}

export async function getCurrentUserId(instance: IPublicClientApplication): Promise<number> {
  const token = await getSharePointToken(instance);
  const r = await fetch(`${spSite}/_api/web/currentuser?$select=Id`, {
    headers: { Authorization: `Bearer ${token}`, Accept: "application/json;odata=nometadata" },
  });
  if (!r.ok) throw new Error(`currentuser failed ${r.status}`);
  const data = await r.json();
  return data.Id as number;
}

export async function getCurrentUserInfo(instance: IPublicClientApplication) {
  const token = await getSharePointToken(instance);
  const r = await fetch(`${spSite}/_api/web/currentuser?$select=Id,Title,Email`, {
    headers: { Authorization: `Bearer ${token}`, Accept: "application/json;odata=nometadata" },
  });
  if (!r.ok) throw new Error(`currentuser failed ${r.status}`);
  return (await r.json()) as { Id: number; Title: string; Email: string };
}

// ---------- Create/Update ----------

export async function createApproval(instance: IPublicClientApplication, payload: ApprovalPayload) {
  const token = await getSharePointToken(instance);
  const approverId = await getCurrentUserId(instance);

  const url = `${spSite}/_api/web/lists/getByTitle('${listTitle}')/items`;
  const body: any = {
    Title: payload.title ? String(payload.title) : `Approval - ${new Date().toLocaleString()}`,
    Status: payload.status,
    Comments: payload.comments || "",
    ApprovedbyId: approverId,
    ...(payload.pageUrl ? { PageUrl: payload.pageUrl } : {}),
  };

  const create = await fetch(url, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: "application/json;odata=nometadata",
      "Content-Type": "application/json;odata=nometadata",
    },
    body: JSON.stringify(body),
  });
  if (!create.ok) throw new Error(`Create failed ${create.status}`);
  const item = await create.json();

  // Attach signature if given
  if (payload.signatureDataUrl) {
    const blob = dataUrlToBlob(payload.signatureDataUrl);
    await uploadAttachment(instance, item.Id, "signature.png", blob);
  }

  return item;
}

export async function updateApproval(
  instance: IPublicClientApplication,
  id: number,
  payload: ApprovalPayload
) {
  const token = await getSharePointToken(instance);
  const approverId = await getCurrentUserId(instance);

  const url = `${spSite}/_api/web/lists/getByTitle('${listTitle}')/items(${id})`;
  const body: any = {
    Status: payload.status,
    Comments: payload.comments || "",
    ApprovedbyId: approverId,
  };
  if (payload.title) body.Title = payload.title;
  if (payload.pageUrl) body.PageUrl = payload.pageUrl;

  const r = await fetch(url, {
    method: "MERGE",
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: "application/json;odata=nometadata",
      "Content-Type": "application/json;odata=nometadata",
      "IF-MATCH": "*",
    },
    body: JSON.stringify(body),
  });
  if (!r.ok) throw new Error(`Update failed ${r.status}`);

  if (payload.signatureDataUrl) {
    const blob = dataUrlToBlob(payload.signatureDataUrl);
    await uploadAttachment(instance, id, "signature.png", blob);
  }
}

// ---------- Attachments ----------

async function uploadAttachment(
  instance: IPublicClientApplication,
  itemId: number,
  fileName: string,
  fileBlob: Blob
) {
  const token = await getSharePointToken(instance);
  const url = `${spSite}/_api/web/lists/getByTitle('${listTitle}')/items(${itemId})/AttachmentFiles/add(FileName='${encodeURIComponent(
    fileName
  )}')`;

  const r = await fetch(url, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      Accept: "application/json;odata=nometadata",
      "Content-Type": "application/octet-stream",
    },
    body: fileBlob,
  });
  if (!r.ok) throw new Error(`Attachment upload failed ${r.status}`);
}

// ---------- Queries ----------

export type ApprovalItem = {
  Id: number;
  Title: string;
  Status: string;
  Comments?: string;
  PageUrl?: string;
  ApprovedbyId?: number;
  AuthorId?: number;
  Created?: string;
};

export async function fetchMyApprovals(
  instance: IPublicClientApplication,
  top: number = 5
): Promise<ApprovalItem[]> {
  const token = await getSharePointToken(instance);
  const me = await getCurrentUserId(instance);

  const url =
    `${spSite}/_api/web/lists/getByTitle('${listTitle}')/items` +
    `?$select=Id,Title,Status,Comments,PageUrl,ApprovedbyId,AuthorId,Created` +
    `&$filter=ApprovedbyId eq ${me}` +
    `&$orderby=Created desc&$top=${top}`;

  const r = await fetch(url, {
    headers: { Authorization: `Bearer ${token}`, Accept: "application/json;odata=nometadata" },
  });
  if (!r.ok) throw new Error(`Fetch failed ${r.status}`);
  const data = await r.json();
  return data.value as ApprovalItem[];
}

// ---------- Utils ----------

function dataUrlToBlob(dataUrl: string): Blob {
  const [meta, b64] = dataUrl.split(",");
  const mime = /data:(.*?);base64/.exec(meta)?.[1] || "image/png";
  const binStr = atob(b64);
  const len = binStr.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) bytes[i] = binStr.charCodeAt(i);
  return new Blob([bytes], { type: mime });
}
