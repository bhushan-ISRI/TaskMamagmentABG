import React, { useEffect, useState } from "react";
import {useHistory} from 'react-router-dom'
interface Attachment {
  FileName: string;
  ServerRelativeUrl: string;
}

interface TaskManagementAttachmentsProps {
  context: any; // SharePoint context
}

export default function TaskManagementAttachments(props: TaskManagementAttachmentsProps) {
    const History = useHistory();
  const [attachments, setAttachments] = useState<Attachment[]>([]);
  const taskId = getHashParam("TaskID");
  const sourceUrl = getUrlParameter("source");

  function getHashParam(name: string) {
    const h = window.location.hash || "";
    const m = new RegExp(name + "=([^&#/]*)").exec(h);
    return m ? decodeURIComponent(m[1]) : "";
  }
  function getUrlParameter(name: string) {
    const url = window.location.href;
    name = name.replace(/[\[\]]/g, "\\$&");
    const regex = new RegExp("[?&]" + name + "(=([^&#]*)|&|#|$)"),
      results = regex.exec(url);
    if (!results) return "";
    if (!results[2]) return "";
    return decodeURIComponent(results[2].replace(/\+/g, " "));
  }

  useEffect(() => {
    if (taskId) fetchAttachments(taskId);
  }, [taskId]);

  async function fetchAttachments(id: string) {
    try {
      const url =
        `${props.context.pageContext.web.absoluteUrl}` +
        `/_api/web/lists/getbytitle('GenericTasks')/items(${id})?$select=AttachmentFiles&$expand=AttachmentFiles`;
      const res = await fetch(url, {
        headers: { Accept: "application/json;odata=verbose" },
      });
      const data = await res.json();
      const att = data.d.AttachmentFiles.results || [];
      setAttachments(att);
    } catch (error) {
      console.error("Error fetching attachments:", error);
    }
  }

  function handleClose() {
    const handlecloserequest = getUrlParameter("source")
    History.goBack();
  }

  return (
    <div className="panel panel-default">
      <div className="panel-body">
        <div className="form-horizontal">
          <div className="col-sm-12">
            <div className="form-group">
              <div className="col-sm-6">
                <label>Attachments:</label>
                <table className="table table-bordered" id="tblAttachment">
                  <tbody>
                    {attachments.length > 0 ? (
                      attachments.map((att, index) => (
                        <tr key={index}>
                          <td>
                            {index + 1}.{" "}
                            <a href={att.ServerRelativeUrl} target="_blank" rel="noreferrer">
                              {att.FileName}
                            </a>
                          </td>
                        </tr>
                      ))
                    ) : (
                      <tr>
                        <td>No attachments found.</td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </div>

            <div style={{ textAlign: "center" }} className="col-sm-12">
              <button type="button" className="btn btn-primary" onClick={handleClose}>
                Close
              </button>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}
