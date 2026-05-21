import React, { useEffect, useState } from "react";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import {useHistory} from 'react-router-dom';
import {
  ClipboardList,
  FileText,
  AlertCircle,
  Calendar,
  Paperclip,
  File,
  Image,
  Video,
  FileArchive,
  Download,
  Moon,
  Sun
} from "lucide-react";
import "../../scss/GenericTaskView.scss"; // make sure path is correct

// GenericTaskView component — replaces the old TMViewForm jQuery page
export default function GenericTaskView(props: ITaskManagmentAbgProps) {
    const History = useHistory()
  const [item, setItem] = useState<any>(null);

  const [loading, setLoading] = useState<boolean>(true);
  const [error, setError] = useState<string | null>(null);
  const [tab, setTab] = useState<"details" | "attachments">("details");
  const [dark, setDark] = useState<boolean>(() => {
    try {
      return localStorage.getItem("gtv-dark") === "1";
    } catch {
      return false;
    }
  });

  // read TMViewID from hash like: #/TMViewForm/TMViewID=123
  function getHashParam(name: string) {
    const h = window.location.hash || "";
    const m = new RegExp(name + "=([^&#/]*)").exec(h);
    return m ? decodeURIComponent(m[1]) : "";
  }

  // get query param: source
  function getParameterByName(name: string, url?: string) {
    if (!url) url = window.location.hash;
    name = name.replace(/[\[\]]/g, "\\$&");
    const regex = new RegExp( name + "(=([^&#]*)|&|#|$)");
    const results = regex.exec(url);
    if (!results) return null;
    if (!results[2]) return "";
    return decodeURIComponent(results[2].replace(/\+/g, " "));
  }

  // redirect: if source provided go there; else navigate home
  function redirectSource() {
    const src = getParameterByName("source", window.location.href) || "";
    if (src) {
     History.push(`/${src}`)
      return;
    }
    // try react-router navigation if available
  
  }

  function formatDate(d?: string) {
    if (!d) return "";
    try {
      const dt = new Date(d);
      return `${dt.getDate()}/${dt.getMonth() + 1}/${dt.getFullYear()}`;
    } catch {
      return d;
    }
  }

  // map status to chip classes (CSS in GenericTaskView.css)
  function statusChipClass(val?: string) {
    if (!val) return "gtv-chip gtv-blue";
    const v = val.toLowerCase();
    if (v.includes("released") || v.includes("approved") || v.includes("validated")) return "gtv-chip gtv-green";
    if (v.includes("pending") || v.includes("not assigned")) return "gtv-chip gtv-yellow";
    if (v.includes("rejected") || v.includes("declined")) return "gtv-chip gtv-red";
    return "gtv-chip gtv-blue";
  }

  function priorityBadgeClass(p?: string) {
    if (!p) return "gtv-priority gtv-pri-neutral";
    const v = p.toLowerCase();
    if (v.includes("high")) return "gtv-priority gtv-pri-high";
    if (v.includes("medium")) return "gtv-priority gtv-pri-medium";
    if (v.includes("normal")) return "gtv-priority gtv-pri-normal";
    if (v.includes("na")) return "gtv-priority gtv-pri-na";
    return "gtv-priority gtv-pri-neutral";
  }

  // file icon by extension
  function fileIconByName(fn: string) {
    const ext = fn.split(".").pop()?.toLowerCase() || "";
    if (["jpg", "jpeg", "png", "gif", "svg"].includes(ext)) return <Image size={18} />;
    if (["mp4", "mov", "webm", "avi"].includes(ext)) return <Video size={18} />;
    if (["zip", "rar", "7z"].includes(ext)) return <FileArchive size={18} />;
    if (["pdf", "doc", "docx", "txt", "md"].includes(ext)) return <File size={18} />;
    return <Paperclip size={18} />;
  }

  function toggleDark() {
    const n = !dark;
    setDark(n);
    try {
      localStorage.setItem("gtv-dark", n ? "1" : "0");
    } catch {}
  }

  // fetch GenericTasks item by ID
  useEffect(() => {
    const id = getHashParam("TMViewID");
    if (!id) {
      setLoading(false);
      return;
    }

    const webUrl = (props.context?.pageContext?.web?.absoluteUrl) || "";
    const endpoint =
      `${webUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items?` +
      `$select=*,ID,TaskOwner/Title,ActionMaster/Title,ActionType/ActionType,ActionSubType/ActionSubType,ParticularsAndDetails,ActionDescription,RelatedStandard/Standard,TypeOfAction/TypeOfAction,ActionOwner/Title,ActionOwnerComments,ActionMasterStatus,Priority,Comments,ActionTaken,CAPA,TargetDate,TimelineExpectedDate,RevisedTargetDate,EstimateDate,StartDate,EndDate,AttachmentFiles&` +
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
        if (Array.isArray(results) && results.length > 0) setItem(results[0]);
        else setItem(null);
      })
      .catch(err => setError(err.message || String(err)))
      .finally(() => setLoading(false));
  }, [props.context]);

  // set root dark class
  useEffect(() => {
    const root = document.getElementById("generic-task-view-root");
    if (root) {
      if (dark) root.classList.add("gtv-dark");
      else root.classList.remove("gtv-dark");
    }
  }, [dark]);

  return (
    <div id="generic-task-view-root" className="gtv-root" style={{ padding: 12 }}>
      <link rel="stylesheet" href="/sites/ABG_TrainingManagement/SiteAssets/Frameworks/bootstrap/3.3.7/bootstrap.min.css" />
      <div className="gtv-sticky no-print">
        <div className="d-flex align-items-center gtv-topbar">
          <div className="gtv-tabs" role="tablist">
            <button className={`gtv-tab ${tab === "details" ? "active" : ""}`} onClick={() => setTab("details")}>Details</button>
            <button className={`gtv-tab ${tab === "attachments" ? "active" : ""}`} onClick={() => setTab("attachments")}>Attachments</button>
          </div>

          <div style={{ marginLeft: "auto", display: "flex", gap: 8 }}>
            <button className="btn btn-outline-secondary btn-sm" onClick={toggleDark} title="Toggle dark mode">
              {dark ? <Sun size={14} /> : <Moon size={14} />}
            </button>
            <button className="btn btn-success btn-sm" onClick={() => window.print()}>
              <Download size={14} style={{ marginRight: 6 }} /> Export / Print
            </button>
          </div>
        </div>
      </div>

      <h3 className="gtv-title">Task View</h3>

      {loading ? (
        <div className="gtv-skeleton">
          <div className="gtv-skel-line" />
          <div className="gtv-skel-line short" />
        </div>
      ) : error ? (
        <div className="text-danger">Error: {error}</div>
      ) : !item ? (
        <div className="text-muted">No record found.</div>
      ) : (
        <>
          {tab === "details" && (
            <div className="gtv-form">

              {/* TIMELINE / ESTIMATE / REVISED */}
              <div className="gtv-section">
                <div className="gtv-section-header">
                  <ClipboardList size={18} />
                  <div className="gtv-section-title">Timeline & Dates</div>
                </div>
                <div className="gtv-section-body">
                  <div>
                    <div className="gtv-field-label">Timeline Expected Date</div>
                    <div className="gtv-field-value">{formatDate(item.TimelineExpectedDate) || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Estimate Date</div>
                    <div className="gtv-field-value">{(item.EstimateDate && item.EstimateDate !== "1969-12-31T18:30:00Z") ? formatDate(item.EstimateDate) : "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Revised Date</div>
                    <div className="gtv-field-value">{formatDate(item.RevisedTargetDate) || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Reason For Revision</div>
                    <div className="gtv-field-value">{item.ReasonforRevision || "—"}</div>
                  </div>
                </div>
              </div>

              {/* ACTION INFO */}
              <div className="gtv-section">
                <div className="gtv-section-header">
                  <FileText size={18} />
                  <div className="gtv-section-title">Action Information</div>
                </div>
                <div className="gtv-section-body">
                  <div>
                    <div className="gtv-field-label">Action Master</div>
                    <div className="gtv-field-value">{item.ActionMaster?.Title || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Action Master Comments</div>
                    <div className="gtv-field-value">{item.ActionMasterComments || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Action Type</div>
                    <div className="gtv-field-value">{item.ActionType?.ActionType || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Action Sub Type</div>
                    <div className="gtv-field-value">{item.ActionSubType?.ActionSubType || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Related Standard</div>
                    <div className="gtv-field-value">{item.RelatedStandard?.Standard || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Type Of Action</div>
                    <div className="gtv-field-value">{item.TypeOfAction?.TypeOfAction || "—"}</div>
                  </div>
                </div>
              </div>

              {/* DESCRIPTIONS */}
              <div className="gtv-section">
                <div className="gtv-section-header">
                  <FileText size={18} />
                  <div className="gtv-section-title">Descriptions</div>
                </div>
                <div className="gtv-section-body">
                  <div>
                    <div className="gtv-field-label">Particulars & Details</div>
                    <div className="gtv-field-value">{item.ParticularsAndDetails || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Action Description</div>
                    <div className="gtv-field-value">{item.ActionDescription || "—"}</div>
                  </div>
                </div>
              </div>

              {/* STATUS & ASSIGNMENT */}
              <div className="gtv-section">
                <div className="gtv-section-header">
                  <AlertCircle size={18} />
                  <div className="gtv-section-title">Status & Assignment</div>
                </div>
                <div className="gtv-section-body">
                  <div>
                    <div className="gtv-field-label">Action Master Status</div>
                    <div className={statusChipClass(item.ActionMasterStatus)}>{item.ActionMasterStatus || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Priority</div>
                    <div><span className={priorityBadgeClass(item.Priority)}>{item.Priority || "—"}</span></div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Action Owner</div>
                    <div className="gtv-field-value">{item.ActionOwner?.Title || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Action Owner Comments</div>
                    <div className="gtv-field-value">{item.ActionOwnerComments || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Task Owner</div>
                    <div className="gtv-field-value">{item.TaskOwner?.Title || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Task Owner Status</div>
                    <div className="gtv-field-value">{item.TaskOwnerStatus || "—"}</div>
                  </div>
                </div>
              </div>

              {/* DATES */}
              <div className="gtv-section">
                <div className="gtv-section-header">
                  <Calendar size={18} />
                  <div className="gtv-section-title">Dates</div>
                </div>
                <div className="gtv-section-body">
                  <div>
                    <div className="gtv-field-label">Target Date</div>
                    <div className="gtv-field-value">{formatDate(item.TargetDate) || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Start Date</div>
                    <div className="gtv-field-value">{formatDate(item.StartDate) || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">End Date</div>
                    <div className="gtv-field-value">{formatDate(item.EndDate) || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">Action Taken</div>
                    <div className="gtv-field-value">{item.ActionTaken || "—"}</div>
                  </div>

                  <div>
                    <div className="gtv-field-label">CAPA</div>
                    <div className="gtv-field-value">{item.CAPA || "—"}</div>
                  </div>
                </div>
              </div>

              {/* close */}
              <div style={{ marginTop: 12 }}>
                <button className="btn btn-primary" onClick={()=>redirectSource()}>Close</button>
              </div>
            </div>
          )}

          {/* ATTACHMENTS TAB */}
          {tab === "attachments" && (
            <div>
              <div className="gtv-section">
                <div className="gtv-section-header">
                  <Paperclip size={18} />
                  <div className="gtv-section-title">Attachments</div>
                </div>

                <div className="gtv-section-body">
                  {Array.isArray(item.AttachmentFiles?.results) && item.AttachmentFiles.results.length > 0 ? (
                    item.AttachmentFiles.results.map((f: any, i: number) => (
                      <div key={i} className="gtv-attachment-row">
                        <div className="gtv-attachment-left">
                          <div className="gtv-attachment-icon">{fileIconByName(f.FileName)}</div>
                          <div>
                            <a href={f.ServerRelativeUrl} target="_blank" rel="noreferrer" className="gtv-attachment-name">{f.FileName}</a>
                            <div className="small text-muted">Click to open</div>
                          </div>
                        </div>
                        <div className="gtv-attachment-actions">
                          <a className="btn btn-sm btn-outline-primary" href={f.ServerRelativeUrl} target="_blank" rel="noreferrer">Open</a>
                          <a className="btn btn-sm btn-outline-secondary" href={f.ServerRelativeUrl} download>Download</a>
                        </div>
                      </div>
                    ))
                  ) : (
                    <div className="text-muted">No attachments available.</div>
                  )}
                </div>
              </div>

              <div style={{ marginTop: 12 }}>
                <button className="btn btn-primary" onClick={()=>redirectSource()}>Close</button>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}
