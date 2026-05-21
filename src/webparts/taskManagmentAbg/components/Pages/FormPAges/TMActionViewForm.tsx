import React, { useEffect, useState } from "react";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import {
  FileText,
  ClipboardList,
  AlertCircle,
  Calendar,
  Download,
  Moon,
  Sun,
  Paperclip,
  File,
  Image,
  Video,
  FileArchive
} from "lucide-react";
import "../../scss/TMActionForm.scss"; // <- make sure path matches where you store the CSS
import { useHistory } from "react-router-dom";
export default function ActionView(props: ITaskManagmentAbgProps) {
  const [item, setItem] = useState<any>(null);
  const [loading, setLoading] = useState<boolean>(true);
  const [error, setError] = useState<string | null>(null);
  const [tab, setTab] = useState<"details" | "attachments">("details");
  const [dark, setDark] = useState<boolean>(() => {
    try { return localStorage.getItem("av-dark") === "1"; } catch { return false; }
  });
const History = useHistory();
  // helper: read TaskActionID from hash (#/TMActionViewForm/TaskActionID=1352)
  function getHashParam(name: string) {
    const h = window.location.hash || "";
    const m = new RegExp(name + "=([^&#/]*)").exec(h);
    return m ? decodeURIComponent(m[1]) : "";
  }

  // format date dd/mm/yyyy
  function formatDate(d?: string) {
    if (!d) return "";
    const dt = new Date(d);
    return `${dt.getDate()}/${dt.getMonth() + 1}/${dt.getFullYear()}`;
  }

  // status chip color mapping (returns class names defined in CSS)
  function statusChipClass(val?: string) {
    if (!val) return "av-chip blue";
    const v = val.toLowerCase();
    if (v.includes("released") || v.includes("approved") || v.includes("validated")) return "av-chip green";
    if (v.includes("pending") || v.includes("not assigned")) return "av-chip yellow";
    if (v.includes("rejected") || v.includes("declined")) return "av-chip red";
    return "av-chip blue";
  }

  function priorityBadgeClass(p?: string) {
    if (!p) return "av-priority bg-secondary text-white";
    const v = p.toLowerCase();
    if (v.includes("high")) return "av-priority bg-danger text-white";
    if (v.includes("medium")) return "av-priority bg-warning text-dark";
    if (v.includes("normal")) return "av-priority bg-primary text-white";
    if (v.includes("na")) return "av-priority bg-secondary text-white";
    return "av-priority bg-secondary text-white";
  }

  // icon by file type
  function fileIconByName(fn: string) {
    const ext = fn.split(".").pop()?.toLowerCase() || "";
    if (["jpg", "jpeg", "png", "gif", "svg"].includes(ext)) return <Image size={18} />;
    if (["mp4", "mov", "webm", "avi"].includes(ext)) return <Video size={18} />;
    if (["zip", "rar", "7z"].includes(ext)) return <FileArchive size={18} />;
    if (["pdf", "doc", "docx", "txt", "md"].includes(ext)) return <File size={18} />;
    return <Paperclip size={18} />;
  }

  // toggle dark mode (persist)
  function toggleDark() {
    const n = !dark;
    setDark(n);
    try { localStorage.setItem("av-dark", n ? "1" : "0"); } catch {}
  }

  // redirect to 'source' query param if present
const redirectSource = () => {
  const src = getHashParam("source");

  if (src && src !== "") {
    // window.location.href = src; 
    History.push(src)       // redirect to source URL
  } else {
    History.push("/ActionMaster");           // redirect to home
  }
};


  // print/export
  function printPage() {
    window.print();
  }

  useEffect(() => {
    const id = getHashParam("TaskActionID");
    if (!id) { setLoading(false); return; }

    const webUrl = (props.context?.pageContext?.web?.absoluteUrl) || "";
    const endpoint =
      `${webUrl}/_api/web/lists/GetByTitle('GenericActions')/Items?` +
      `$select=*,TaskOwner/Title,ActionMaster/Title,ActionType/ActionType,ActionSubType/ActionSubType,ParticularsAndDetails,ActionDescription,RelatedStandard/Standard,TypeOfAction/TypeOfAction,ActionOwner/Title,ActionMasterStatus,Priority,AttachmentFiles&` +
      `$expand=TaskOwner,ActionMaster,ActionType,ActionSubType,RelatedStandard,TypeOfAction,ActionOwner,AttachmentFiles&` +
      `$filter=ID eq '${id}'&$top=1`;

    setLoading(true);
    fetch(endpoint, {
      method: "GET",
      headers: { Accept: "application/json;odata=verbose" },
      credentials: "same-origin"
    })
      .then(res => {
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        return res.json();
      })
      .then(json => {
        const results = json?.d?.results;
        setItem(Array.isArray(results) && results.length ? results[0] : null);
      })
      .catch(err => setError(err.message))
      .finally(() => setLoading(false));
  }, []);

  // apply dark root class
  useEffect(() => {
    const root = document.getElementById("actionview-root");
    if (!root) return;
    if (dark) root.classList.add("av-dark"); else root.classList.remove("av-dark");
  }, [dark]);

  return (
    <div id="actionview-root" className="av-form" style={{ padding: 12 }}>
      {/* Sticky header with tabs and actions */}
      <div className="av-sticky" style={{ marginBottom: 14 }}>
        <div className="d-flex align-items-center gap-3">
          <div className="av-tabs" role="tablist" style={{ alignItems: "center" }}>
            <button
              className={`av-tab ${tab === "details" ? "active" : ""}`}
              onClick={() => setTab("details")}
            >
              Details
            </button>
            <button
              className={`av-tab ${tab === "attachments" ? "active" : ""}`}
              onClick={() => setTab("attachments")}
            >
              Attachments
            </button>
          </div>

          <div style={{ marginLeft: "auto", display: "flex", gap: 8 }}>
            <button className="btn btn-outline-secondary btn-sm no-print" onClick={toggleDark} title="Toggle dark mode" style={{display:"none"}}>
              {dark ? <Sun size={14} /> : <Moon size={14} />}
            </button>
            <button className="btn btn-success btn-sm no-print" onClick={printPage}>
              <Download size={14} style={{ marginRight: 6 }} /> Export / Print
            </button>
          </div>
        </div>
      </div>

      {/* Title */}
      <h3 style={{ marginBottom: 14 }}>Action View</h3>

      {loading ? (
        <div className="text-muted">Loading...</div>
      ) : error ? (
        <div className="text-danger">Error: {error}</div>
      ) : !item ? (
        <div className="text-muted">No record found.</div>
      ) : (
        <>
          {/* DETAILS TAB */}
          {tab === "details" && (
            <>
              {/* SECTION: Action Information (always open) */}
              <div>
                <div className="av-section-header" aria-expanded="true">
                  <ClipboardList size={18} />
                  <div style={{ marginLeft: 6, fontWeight: 600 }}>Action Information</div>
                </div>

                <div className="av-section-body">
                  <div>
                    <div className="av-field-label">Action Master</div>
                    <div className="av-field-value">{item.ActionMaster?.Title || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Action Master Comments</div>
                    <div className="av-field-value">{item.ActionMasterComments || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Action Type</div>
                    <div className="av-field-value">{item.ActionType?.ActionType || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Action Sub Type</div>
                    <div className="av-field-value">{item.ActionSubType?.ActionSubType || "—"}</div>
                  </div>
                </div>
              </div>

              {/* SECTION: Descriptions */}
              <div>
                <div className="av-section-header">
                  <FileText size={18} />
                  <div style={{ marginLeft: 6, fontWeight: 600 }}>Descriptions</div>
                </div>

                <div className="av-section-body">
                  <div>
                    <div className="av-field-label">Particulars & Details</div>
                    <div className="av-field-value">{item.ParticularsAndDetails || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Action Description</div>
                    <div className="av-field-value">{item.ActionDescription || "—"}</div>
                  </div>
                </div>
              </div>

              {/* SECTION: Status & Assignment */}
              <div>
                <div className="av-section-header">
                  <AlertCircle size={18} />
                  <div style={{ marginLeft: 6, fontWeight: 600 }}>Status & Assignment</div>
                </div>

                <div className="av-section-body">
                  <div>
                    <div className="av-field-label">Action Master Status</div>
                    <div className={statusChipClass(item.ActionMasterStatus)}>{item.ActionMasterStatus || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Priority</div>
                    <div><span className={priorityBadgeClass(item.Priority)}>{item.Priority || "—"}</span></div>
                  </div>

                  <div>
                    <div className="av-field-label">Action Owner</div>
                    <div className="av-field-value">{item.ActionOwner?.Title || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Action Owner Status</div>
                    <div className="av-field-value">{item.ActionOwnerStatus || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Task Owner</div>
                    <div className="av-field-value">{item.TaskOwner?.Title || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Task Owner Status</div>
                    <div className="av-field-value">{item.TaskOwnerStatus || "—"}</div>
                  </div>
                </div>
              </div>

              {/* SECTION: Dates */}
              <div>
                <div className="av-section-header">
                  <Calendar size={18} />
                  <div style={{ marginLeft: 6, fontWeight: 600 }}>Dates</div>
                </div>

                <div className="av-section-body">
                  <div>
                    <div className="av-field-label">Target Date</div>
                    <div className="av-field-value">{formatDate(item.TargetDate) || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">Start Date</div>
                    <div className="av-field-value">{formatDate(item.StartDate) || "—"}</div>
                  </div>

                  <div>
                    <div className="av-field-label">End Date</div>
                    <div className="av-field-value">{formatDate(item.EndDate) || "—"}</div>
                  </div>
                </div>
              </div>

              {/* Close button */}
              <div style={{ marginTop: 16 }}>
                <button className="btn btn-light" onClick={redirectSource}>Close</button>
              </div>
            </>
          )}

          {/* ATTACHMENTS TAB */}
          {tab === "attachments" && (
            <div>
              <div className="av-section-header">
                <Paperclip size={18} />
                <div style={{ marginLeft: 6, fontWeight: 600 }}>Attachments</div>
              </div>

              <div style={{ marginTop: 12 }}>
                {Array.isArray(item.AttachmentFiles?.results) && item.AttachmentFiles.results.length > 0 ? (
                  <div style={{ display: "grid", gap: 12 }}>
                    {item.AttachmentFiles.results.map((f: any, idx: number) => (
                      <div key={idx} className="av-attachment d-flex align-items-center justify-content-between" style={{ padding: 10 }}>
                        <div style={{ display: "flex", gap: 12, alignItems: "center" }}>
                          <div style={{ width: 36, height: 36, display: "flex", alignItems: "center", justifyContent: "center", borderRadius: 6, background: "#f7f7f8" }}>
                            {fileIconByName(f.FileName)}
                          </div>
                          <div>
                            <a href={f.ServerRelativeUrl} target="_blank" rel="noreferrer" className="fw-semibold">{f.FileName}</a>
                            <div className="small text-muted">Click to open</div>
                          </div>
                        </div>

                        <div style={{ display: "flex", gap: 8 }}>
                          <a className="btn btn-sm btn-outline-primary" href={f.ServerRelativeUrl} target="_blank" rel="noreferrer">Open</a>
                          <a className="btn btn-sm btn-outline-secondary" href={f.ServerRelativeUrl} download>Download</a>
                        </div>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div className="text-muted">No attachments available.</div>
                )}
              </div>

              <div style={{ marginTop: 16 }}>
                <button className="btn btn-light" onClick={redirectSource}>Close</button>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}
