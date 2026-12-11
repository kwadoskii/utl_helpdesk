"use client";

import { useEffect, useState } from "react";
import type { AccountInfo, PublicClientApplication } from "@azure/msal-browser";
import { MessageAttachment } from "@/lib/types";
import { ExternalLink, FileDown, FileImage, FileText, File } from "lucide-react";

type Props = {
  ticketId: string;
  attachment: MessageAttachment;
  instance: PublicClientApplication;
  account: AccountInfo;
  sender: boolean;
};

const API_URL = (process.env.NEXT_PUBLIC_API_URL || "http://localhost:4000/api").replace(/\/$/, "");

export default function AttachmentPreview({
  ticketId,
  attachment,
  instance,
  account,
  sender,
}: Props) {
  const [fileUrl, setFileUrl] = useState("");
  const [error, setError] = useState("");

  function formatFileSize(size: number) {
    if (!size) return "";

    if (size < 1024) return `${size} B`;
    if (size < 1024 * 1024) return `${(size / 1024).toFixed(1)} KB`;

    return `${(size / (1024 * 1024)).toFixed(1)} MB`;
  }

  useEffect(() => {
    let objectUrl = "";

    async function loadAttachment() {
      try {
        const token = await instance.acquireTokenSilent({
          account,
          scopes: [process.env.NEXT_PUBLIC_ENTRA_API_SCOPE || "User.Read"],
        });

        const response = await fetch(
          `${API_URL}/tickets/${ticketId}/attachments/${encodeURIComponent(
            attachment.storageName,
          )}`,
          {
            headers: {
              Authorization: `Bearer ${token.accessToken}`,
            },
            cache: "no-store",
          },
        );

        if (!response.ok) {
          throw new Error(`Could not load attachment (${response.status}).`);
        }

        const blob = await response.blob();
        objectUrl = URL.createObjectURL(blob);
        setFileUrl(objectUrl);
      } catch (err) {
        setError(err instanceof Error ? err.message : "Could not load attachment.");
      }
    }

    void loadAttachment();

    return () => {
      if (objectUrl) URL.revokeObjectURL(objectUrl);
    };
  }, [ticketId, attachment.storageName, instance, account]);

  const mime = attachment.mimeType?.toLowerCase() || "";
  const name = attachment.originalName;

  const isImage = mime.startsWith("image/") || /\.(jpg|jpeg|png|gif|webp|bmp)$/i.test(name);
  const isPdf = mime === "application/pdf" || /\.pdf$/i.test(name);
  const isText = mime.startsWith("text/") || /\.txt$/i.test(name);
  const isWord =
    /\.(doc|docx)$/i.test(name) || mime.includes("wordprocessingml") || mime.includes("msword");

  if (error) {
    return (
      <p className="text-xs text-red-500">
        {attachment.originalName}: {error}
      </p>
    );
  }

  if (!fileUrl) {
    return <p className="text-xs text-gray-500">Loading {attachment.originalName}...</p>;
  }

  if (isImage) {
    return (
      <div className={`space-y-2 ${sender ? "self-end" : "self-start"}`}>
        <a href={fileUrl} target="_blank" rel="noopener noreferrer">
          <img
            src={fileUrl}
            alt={attachment.originalName}
            className="max-w-full md:max-h-[100px] rounded-lg border dark:border-[--border] object-contain cursor-pointer"
          />
        </a>
        <p className="text-xs text-gray-500 !mt-0.5">{attachment.originalName}</p>
      </div>
    );
  }

  if (isPdf) {
    return (
      <div
        className={`rounded-lg border dark:border-[--border] overflow-hidden w-[90%] ${sender ? "self-end" : "self-start"}`}
      >
        <div className="flex items-center justify-between gap-3 p-3 bg-gray-50 dark:bg-[#151a2b]">
          <div className="flex items-center gap-2 min-w-0">
            <FileText size={20} className="text-red-500 shrink-0" />

            <div className="min-w-0">
              <p className="text-sm font-medium truncate">{attachment.originalName}</p>
              <p className="text-xs text-gray-500">
                PDF {attachment.size ? `· ${formatFileSize(attachment.size)}` : ""}
              </p>
            </div>
          </div>

          <a
            href={fileUrl}
            target="_blank"
            rel="noopener noreferrer"
            className="text-sm text-indigo-500 flex items-center gap-1 shrink-0"
          >
            Open <ExternalLink size={14} />
          </a>
        </div>
      </div>
    );
  }

  return (
    <a
      href={fileUrl}
      target="_blank"
      rel="noopener noreferrer"
      download={!isText}
      className="flex items-center justify-between gap-3 p-3 rounded-lg border dark:border-[--border] hover:bg-gray-50 dark:hover:bg-[#151a2b] transition"
    >
      <div className="flex items-center gap-3 min-w-0">
        {isWord ? (
          <FileText size={22} className="text-blue-500 shrink-0" />
        ) : isText ? (
          <File size={22} className="text-gray-500 shrink-0" />
        ) : (
          <FileImage size={22} className="text-indigo-500 shrink-0" />
        )}

        <div className="min-w-0">
          <p className="text-sm font-medium truncate">{attachment.originalName}</p>
          <p className="text-xs text-gray-500">
            {isWord ? "Word document" : isText ? "Text file" : "Attachment"}
            {attachment.size ? ` · ${formatFileSize(attachment.size)}` : ""}
          </p>
        </div>
      </div>

      <FileDown size={18} className="text-gray-500 shrink-0" />
    </a>
  );
}
