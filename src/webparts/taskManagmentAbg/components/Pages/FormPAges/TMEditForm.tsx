import React, { useEffect, useState } from "react";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import '../../scss/TMeditForm.scss'
import {useHistory} from 'react-router-dom';
export default function TaskManagementForm(props:ITaskManagmentAbgProps) {
    const History = useHistory()
    const [activeTab, setActiveTab] = useState("details");
  const [formData, setFormData] = useState({
    actionType: "",
    actionSubType: "",
    particulars: "",
    relatedStandard: "",
    actionDescription: "",
    typeOfAction: "",
    assignedBy: "",
    priority: "",
    targetDate: "",
    taskDescription: "",
    status: "",
    capa: "",
    startDate: "",
    endDate: "",
    actionTaken: "",
    attachments: [],
  });

  const [files, setFiles] = useState([]);
  const taskId = getHashParam("TaskID");
  function getHashParam(name: string) {
    const h = window.location.hash || "";
    const m = new RegExp(name + "=([^&#/]*)").exec(h);
    return m ? decodeURIComponent(m[1]) : "";
  }

  const sourceUrl = new URLSearchParams(window.location.href).get("source");

  // ------------------------
  // LOAD ITEM DATA
  // ------------------------
  function redirectSource() {
    const src = getParameterByName("source", window.location.href) || "";
    if (src) {
     History.push(`/${src}`)
      return;
    }
    // try react-router navigation if available
  
  }
  useEffect(() => {
    if (taskId) loadItem(taskId);
  }, [taskId]);

  async function loadItem(id) {
    const url =
      `${props.context.pageContext.web.absoluteUrl}` +
      `/_api/web/lists/getbytitle('GenericTasks')/items(${id})` +
      `?$select=*,ActionType/ActionType,ActionSubType/ActionSubType,RelatedStandard/Standard,` +
      `Author/Title,TypeOfAction/TypeOfAction,AttachmentFiles` +
      `&$expand=ActionType,ActionSubType,RelatedStandard,Author,TypeOfAction,AttachmentFiles`;

    const res = await fetch(url, {
      headers: { Accept: "application/json;odata=verbose" },
    });

    const data = await res.json();
    let d = data.d;

    setFormData({
      actionType: d.ActionType?.ActionType,
      actionSubType: d.ActionSubType?.ActionSubType,
      particulars: d.ParticularsAndDetails,
      relatedStandard: d.RelatedStandard?.Standard,
      actionDescription: d.ActionDescription,
      typeOfAction: d.TypeOfAction?.TypeOfAction,
      assignedBy: d.Author?.Title,
      priority: d.Priority,
      targetDate: formatDate(d.TargetDate),
      taskDescription: d.TaskDescription,
      status: d.TaskOwnerStatus,
      capa: d.CAPA,
      startDate: formatDate(d.StartDate),
      endDate: formatDate(d.EndDate),
      actionTaken: d.ActionTaken,
      attachments: d.AttachmentFiles.results?.map((a) => ({
        name: a.FileName,
        url: a.ServerRelativeUrl,
      })) || [],
    });
  }

  // ------------------------
  // FORMAT DATE
  // ------------------------
  function formatDate(dateStr) {
    if (!dateStr) return "";
    const d = new Date(dateStr);
    const m = d.getMonth() + 1;
    const day = d.getDate();
    const year = d.getFullYear();
    return `${m}/${day}/${year}`;
  }

  // ------------------------
  // HANDLE ATTACHMENTS
  // ------------------------
  function handleFileChange(e) {
    setFiles([...e.target.files]);
  }

async function uploadAttachments(id) {
  const digest = props.context.pageContext.legacyPageContext.formDigestValue;

  for (const file of files) {
    const arrayBuffer = await file.arrayBuffer();

    await fetch(
      `${props.context.pageContext.web.absoluteUrl}` +
        `/_api/web/lists/getbytitle('GenericTasks')/items(${id})/AttachmentFiles/add(FileName='${file.name}')`,
      {
        method: "POST",
        body: arrayBuffer,
        headers: {
          Accept: "application/json;odata=verbose",
          "X-RequestDigest": digest
        }
      }
    );
  }
}

  // ------------------------
  // SAVE / UPDATE ITEM
  // ------------------------
    function getParameterByName(name: string, url?: string) {
    if (!url) url = window.location.hash;
    name = name.replace(/[\[\]]/g, "\\$&");
    const regex = new RegExp( name + "(=([^&#]*)|&|#|$)");
    const results = regex.exec(url);
    if (!results) return null;
    if (!results[2]) return "";
    return decodeURIComponent(results[2].replace(/\+/g, " "));
  }

 async function handleSave() {
  const digest = props.context.pageContext.legacyPageContext.formDigestValue;

  const updateData = {
    __metadata: { type: "SP.Data.GenericTasksListItem" },
    ActionTaken: formData.actionTaken,
    TaskOwnerStatus: formData.status,
    CAPA: formData.capa,
    StartDate: formData.startDate ? new Date(formData.startDate) : null,
    EndDate: formData.endDate ? new Date(formData.endDate) : null,
  };

  await fetch(
    `${props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('GenericTasks')/items(${taskId})`,
    {
      method: "POST",
      body: JSON.stringify(updateData),
      headers: {
        Accept: "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
        "X-RequestDigest": digest,
        "IF-MATCH": "*",
        "X-HTTP-Method": "MERGE",
      },
    }
  );

  if (files.length > 0) {
    await uploadAttachments(taskId);
  }

  alert("Saved Successfully");
 const src = getParameterByName("source", window.location.href) || "";
    if (src) {
     History.push(`/${src}`)
      return;
    }
}


return (
  <div className="tm-container">

    <div className="tm-tabs">
      <button 
        className={`tm-tab ${activeTab === "details" ? "tm-tab-active" : ""}`}
        onClick={() => setActiveTab("details")}
      >
        Details
      </button>

      <button 
        className={`tm-tab ${activeTab === "attachments" ? "tm-tab-active" : ""}`}
        onClick={() => setActiveTab("attachments")}
      >
        Attachments
      </button>
    </div>


    {/* ---------- CARD ---------- */}
    <div className="tm-card">

      {/* =======================
          DETAILS TAB CONTENT
      ======================== */}
      {activeTab === "details" && (
        <>
          {/* -------- Section: Action Information -------- */}
          <div className="tm-section">
            <div className="tm-section-title">
              <span className="tm-icon">📄</span> Action Information
            </div>

            <div className="tm-row">
              <div className="tm-col-label">Assigned By</div>
              <div className="tm-col-value">{formData.assignedBy}</div>

              <div className="tm-col-label">Action Master Comments</div>
              <div className="tm-col-value">{formData.actionDescription}</div>
            </div>

            <div className="tm-row">
              <div className="tm-col-label">Action Type</div>
              <div className="tm-col-value">{formData.actionType}</div>

              <div className="tm-col-label">Action Sub Type</div>
              <div className="tm-col-value">{formData.actionSubType}</div>
            </div>
          </div>

          {/* -------- Section: Descriptions -------- */}
          <div className="tm-section">
            <div className="tm-section-title">
              <span className="tm-icon">📝</span> Descriptions
            </div>

            <div className="tm-row">
              <div className="tm-col-label">Particulars & Details</div>
              <div className="tm-col-value">{formData.particulars}</div>

              <div className="tm-col-label">Action Description</div>
              <div className="tm-col-value">{formData.actionDescription}</div>
            </div>
          </div>

          {/* -------- Section: Status -------- */}
          <div className="tm-section">
            <div className="tm-section-title">
              <span className="tm-icon">⚡</span> Status & Assignment
            </div>

            <div className="tm-row">
              <div className="tm-col-label">Priority</div>
              <div className="tm-col-value">{formData.priority}</div>

              <div className="tm-col-label">Task Owner</div>
              <div className="tm-col-value">{formData.assignedBy}</div>
            </div>

            <div className="tm-row">
              <div className="tm-col-label">Start Date</div>
              <div className="tm-col-value">{formData.startDate}</div>

              <div className="tm-col-label">End Date</div>
              <div className="tm-col-value">{formData.endDate}</div>
            </div>

            <div className="tm-row">
              <div className="tm-col-label">Action Taken</div>
              <div className="tm-col-value">
                <textarea
                  className="tm-input"
                  disabled={true}
                  value={formData.actionTaken}
                  onChange={(e) =>
                    setFormData({ ...formData, actionTaken: e.target.value })
                  }
                />
              </div>

              <div className="tm-col-label">Add Attachments</div>
              <div className="tm-col-value">
                <input type="file" multiple onChange={handleFileChange} />
              </div>
            </div>
          </div>
        </>
      )}

      {/* =======================
          ATTACHMENTS TAB CONTENT
      ======================== */}
      {activeTab === "attachments" && (
        <div className="tm-section">
          <div className="tm-section-title">
            <span className="tm-icon">📎</span> Attachments
          </div>

          <ul className="tm-attachment-list">
            {formData.attachments.length === 0 && (
              <li>No existing attachments</li>
            )}

            {formData.attachments.map((a, index) => (
              <li key={index}>
                <a href={a.url} target="_blank">{a.name}</a>
              </li>
            ))}
          </ul>
        </div>
      )}

      {/* ---------- ACTION BUTTONS ---------- */}
      <div className="tm-actions">
        <button className="tm-btn-primary" onClick={handleSave}>
          Save
        </button>
        <button className="tm-btn-secondary" onClick={() =>redirectSource()}>
          Cancel
        </button>
      </div>

    </div>
  </div>
);

}
