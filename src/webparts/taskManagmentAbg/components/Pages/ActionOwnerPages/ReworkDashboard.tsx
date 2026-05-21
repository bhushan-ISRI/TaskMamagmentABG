import * as React from "react";
import { useEffect, useMemo, useState } from "react";
import { Icon, Dropdown, IDropdownOption, useTheme } from "@fluentui/react";
import { useHistory } from "react-router-dom";
import * as XLSX from "xlsx";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import "../../scss/NotReleasedTable.scss"; // shared glass styles (or use RejectedTasks.scss)

type Row = {
  ID: number;
  ActionType?: { ActionType?: string } | string;
  ActionSubType?: { ActionSubType?: string } | string;
  ParticularsAndDetails?: string;
  ActionTaken?: string;
  ActionDescription?: string;
  RelatedStandard?: { Standard?: string } | string;
  TypeOfAction?: { TypeOfAction?: string } | string;
  TaskDescription?: string;
  TaskOwner?: { Title?: string } | string;
  Priority?: string;
  TargetDate?: string;
  TaskOwnerStatus?: string;
  Attachments?: boolean;
  AttachmentFiles?: any[]; // if API returns files array
  [k: string]: any;
};

const fmtDate = (raw?: string) => {
  if (!raw) return "";
  const d = new Date(raw);
  if (Number.isNaN(d.getTime())) return raw;
  const dd = String(d.getDate()).padStart(2, "0");
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const yyyy = d.getFullYear();
  return `${dd}/${mm}/${yyyy}`;
};

const RejectedTasksReact: React.FC<ITaskManagmentAbgProps> = (props) => {
  const History = useHistory();
  const theme = useTheme();

  const [items, setItems] = useState<Row[]>([]);
  const [filtered, setFiltered] = useState<Row[]>([]);
  const [loading, setLoading] = useState<boolean>(true);
  const [expandedRow, setExpandedRow] = useState<number | null>(null);

  const [filters, setFilters] = useState({
    ActionType: "",
    ActionSubType: "",
    TaskOwner: "",
    Priority: "",
    TaskOwnerStatus: "",
  });

  const pageSize = 10;
  const [page, setPage] = useState(1);

  const siteUrl = (props as any).context?.pageContext?.web?.absoluteUrl;
  const userId = (props as any).context?.pageContext?.legacyPageContext?.userId;

  // load data
  const loadData = async () => {
    setLoading(true);
    try {
      const select =
        `ID,ActionType/ActionType,ActionSubType/ActionSubType,ParticularsAndDetails,ActionTaken,ActionDescription,` +
        `RelatedStandard/Standard,TypeOfAction/TypeOfAction,TaskDescription,TaskOwner/Title,Priority,TargetDate,TaskOwnerStatus,AttachmentFiles`;
      const expand = `ActionType,ActionSubType,RelatedStandard,TypeOfAction,TaskOwner,AttachmentFiles`;
      const filter = `ActionOwnerStatus eq 'Rejected' and ActionOwner eq '${userId}'`;
      const url = `${siteUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items?$select=${encodeURIComponent(
        select
      )}&$expand=${encodeURIComponent(expand)}&$filter=${encodeURIComponent(filter)}&$top=5000`;

      const res = await fetch(url, { headers: { Accept: "application/json;odata=verbose" } });
      const json = await res.json();
      const results = (json?.d?.results || []) as any[];

      const formatted: Row[] = results.map((d) => ({
        ID: d.ID ?? d.Id,
        ActionType: (d.ActionType && (d.ActionType.ActionType || d.ActionType)) || "",
        ActionSubType: (d.ActionSubType && (d.ActionSubType.ActionSubType || d.ActionSubType)) || "",
        ParticularsAndDetails: d.ParticularsAndDetails || "",
        ActionTaken: d.ActionTaken || "",
        ActionDescription: d.ActionDescription || "",
        RelatedStandard: (d.RelatedStandard && (d.RelatedStandard.Standard || d.RelatedStandard)) || "",
        TypeOfAction: (d.TypeOfAction && (d.TypeOfAction.TypeOfAction || d.TypeOfAction)) || "",
        TaskDescription: d.TaskDescription || "",
        TaskOwner: (d.TaskOwner && (d.TaskOwner.Title || d.TaskOwner)) || "",
        Priority: d.Priority || "",
        TargetDate: d.TargetDate || d.TargetDateTime || "",
        TaskOwnerStatus: d.TaskOwnerStatus || "",
        Attachments: !!d.Attachments || (Array.isArray(d.AttachmentFiles) && d.AttachmentFiles.length > 0),
        AttachmentFiles: d.AttachmentFiles || [],
        ...d,
      }));

      setItems(formatted);
      setFiltered(formatted);
    } catch (err) {
      console.error("RejectedTasks load error:", err);
      setItems([]);
      setFiltered([]);
    } finally {
      setLoading(false);
      setExpandedRow(null);
      setPage(1);
    }
  };

  React.useEffect(() => {
    loadData();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // filters apply
  React.useEffect(() => {
    let data = items.slice();
    Object.entries(filters).forEach(([k, v]) => {
      if (v) data = data.filter((r: any) => {
        // compare as strings, trimmed
        const val = (r[k] ?? "").toString().trim();
        return val === v;
      });
    });
    setFiltered(data);
    setPage(1);
  }, [filters, items]);

  // helpers for options
  const getOptions = (field: string): IDropdownOption[] => {
    const raw = items.map((i) => (i as any)[field]).filter(Boolean).map((x) => (typeof x === "string" ? x : String(x)));
    const unique = Array.from(new Set(raw));
    return [{ key: "", text: "All" }].concat(unique.map((u) => ({ key: u, text: u })));
  };

  // pagination slice
  const paginated = useMemo(() => {
    const start = (page - 1) * pageSize;
    return filtered.slice(start, start + pageSize);
  }, [filtered, page]);

  // toggle expand
  const toggleExpand = (id: number) => setExpandedRow((p) => (p === id ? null : id));

  // export excel
  const exportExcel = () => {
    const flat = items.map((r) => ({
      ID: r.ID,
      ActionType: (r.ActionType as any) || "",
      ActionSubType: (r.ActionSubType as any) || "",
      ParticularsAndDetails: r.ParticularsAndDetails || "",
      ActionTaken: r.ActionTaken || "",
      ActionDescription: r.ActionDescription || "",
      RelatedStandard: (r.RelatedStandard as any) || "",
      TypeOfAction: (r.TypeOfAction as any) || "",
      TaskDescription: r.TaskDescription || "",
      TaskOwner: (r.TaskOwner as any) || "",
      Priority: r.Priority || "",
      TargetDate: fmtDate(r.TargetDate),
      TaskOwnerStatus: r.TaskOwnerStatus || "",
    }));
    const ws = XLSX.utils.json_to_sheet(flat);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "RejectedTasks");
    XLSX.writeFile(wb, "Rejected_Tasks.xlsx");
  };

  return (
    <div
      className="nr-glass-wrapper"
      style={{
        "--bg": theme.semanticColors.bodyBackground,
        "--text": theme.semanticColors.bodyText,
        "--card": theme.semanticColors.bodyStandoutBackground,
        "--border": theme.semanticColors.bodyDivider,
        "--accent": theme.palette?.themePrimary,
      } as React.CSSProperties}
    >
      {/* <h2 style={{ textAlign: "center", marginBottom: 18 }}>Rework Tasks</h2> */}

      <div className="mb-3" style={{ display: "flex", alignItems: "center", justifyContent: "space-between" }}>
        <div className="nr-header mb-0">
          <h2>Rework Tasks</h2>
        </div>
        {/* Export Button */}
        <div>
          <button className="excel-btn btn-danger" onClick={exportExcel}>
            <Icon iconName="ExcelDocument" /> Export to Excel
          </button>
        </div>
      </div>

      {/* <div>
        <button className="excel-btn" onClick={exportExcel} style={{ display: "inline-flex", alignItems: "center", gap: 8 }}>
          <Icon iconName="ExcelDocument" /> Export to Excel
        </button>
      </div> */}
      <div style={{ justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>   {/*display: "flex", */}
        <div>
          {/* Filter bar - same style as other tables  style={{ display: "flex", gap: 8 }} */}
          <div className="nr-filters glass" style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <Dropdown
              label="Action Type"
              options={getOptions("ActionType")}
              selectedKey={filters.ActionType}
              onChange={(e, o) => setFilters({ ...filters, ActionType: (o?.key as string) || "" })}
            />
            <Dropdown
              label="Action Subtype"
              options={getOptions("ActionSubType")}
              selectedKey={filters.ActionSubType}
              onChange={(e, o) => setFilters({ ...filters, ActionSubType: (o?.key as string) || "" })}
            />
            <Dropdown
              label="Task Owner"
              options={getOptions("TaskOwner")}
              selectedKey={filters.TaskOwner}
              onChange={(e, o) => setFilters({ ...filters, TaskOwner: (o?.key as string) || "" })}
            />
            <Dropdown
              label="Priority"
              options={getOptions("Priority")}
              selectedKey={filters.Priority}
              onChange={(e, o) => setFilters({ ...filters, Priority: (o?.key as string) || "" })}
            />
            <Dropdown
              label="Task Owner Status"
              options={getOptions("TaskOwnerStatus")}
              selectedKey={filters.TaskOwnerStatus}
              onChange={(e, o) => setFilters({ ...filters, TaskOwnerStatus: (o?.key as string) || "" })}
            />
          </div>
        </div>


      </div>

      <div className="table-glass-wrapper glass">
        {loading ? (
          <div>Loading...</div>
        ) : (
          <div className="table-glass-wrapper ">
            <table className="glass-table expandable-table">
              <thead>
                <tr>
                  <th></th>
                  <th>Action Type</th>
                  <th>Subtype</th>
                  <th>Task Owner</th>
                  <th>Priority</th>
                  <th>Target Date</th>
                  <th>Task Owner Status</th>
                  <th>View</th>
                </tr>
              </thead>

              <tbody>
                {paginated.map((r) => (
                  <React.Fragment key={r.ID}>
                    <tr className="click-row" onClick={() => toggleExpand(r.ID)}>
                      <td>
                        <Icon iconName={expandedRow === r.ID ? "ChevronDown" : "ChevronRight"} />
                      </td>

                      <td>{typeof r.ActionType === "string" ? r.ActionType : (r.ActionType as any)?.ActionType}</td>
                      <td>{typeof r.ActionSubType === "string" ? r.ActionSubType : (r.ActionSubType as any)?.ActionSubType}</td>
                      <td>{typeof r.TaskOwner === "string" ? r.TaskOwner : (r.TaskOwner as any)?.Title}</td>
                      <td>{r.Priority}</td>
                      <td>{fmtDate(r.TargetDate)}</td>
                      <td>{r.TaskOwnerStatus}</td>

                      <td>
                        <Icon
                          iconName="RedEye"
                          className="view-icon"
                          onClick={(e) => {
                            e.stopPropagation();
                            History.push(`/TMViewForm/TaskID=${r.ID}/source=ActionOwner`);
                          }}
                        />
                      </td>
                    </tr>

                    {expandedRow === r.ID && (
                      <tr className="expand-row">
                        <td colSpan={8}>
                          <div className="expand-panel">
                            <h3 className="expand-title">Full Details</h3>

                            <div className="detail-item"><strong>Action Type:</strong> <div className="detail-val">{typeof r.ActionType === "string" ? r.ActionType : (r.ActionType as any)?.ActionType}</div></div>
                            <div className="detail-item"><strong>Action Subtype:</strong> <div className="detail-val">{typeof r.ActionSubType === "string" ? r.ActionSubType : (r.ActionSubType as any)?.ActionSubType}</div></div>
                            <div className="detail-item"><strong>Particulars & Details:</strong> <div className="detail-val">{r.ParticularsAndDetails}</div></div>
                            <div className="detail-item"><strong>Action Taken:</strong> <div className="detail-val">{r.ActionTaken}</div></div>
                            <div className="detail-item"><strong>Action Description:</strong> <div className="detail-val">{r.ActionDescription}</div></div>
                            <div className="detail-item"><strong>Related Standard:</strong> <div className="detail-val">{typeof r.RelatedStandard === "string" ? r.RelatedStandard : (r.RelatedStandard as any)?.Standard}</div></div>
                            <div className="detail-item"><strong>Type Of Action:</strong> <div className="detail-val">{typeof r.TypeOfAction === "string" ? r.TypeOfAction : (r.TypeOfAction as any)?.TypeOfAction}</div></div>
                            <div className="detail-item"><strong>Task Description:</strong> <div className="detail-val">{r.TaskDescription}</div></div>
                            <div className="detail-item"><strong>Task Owner:</strong> <div className="detail-val">{typeof r.TaskOwner === "string" ? r.TaskOwner : (r.TaskOwner as any)?.Title}</div></div>
                            <div className="detail-item"><strong>Priority:</strong> <div className="detail-val">{r.Priority}</div></div>
                            <div className="detail-item"><strong>Target Date:</strong> <div className="detail-val">{fmtDate(r.TargetDate)}</div></div>
                            <div className="detail-item"><strong>Task Owner Status:</strong> <div className="detail-val">{r.TaskOwnerStatus}</div></div>

                            {r.Attachments && (
                              <div style={{ marginTop: 12 }}>
                                <button
                                  className="view-evidence-btn"
                                  onClick={() => History.push(`/TaskManagmentViewAttachment/TaskID=${r.ID}/source=ActionMaster`)}
                                >
                                  View Evidence
                                </button>
                              </div>
                            )}
                          </div>
                        </td>
                      </tr>
                    )}
                  </React.Fragment>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* pagination */}
      <div className="nr-pagination" style={{ marginTop: 12 }}>
        <button disabled={page <= 1} onClick={() => setPage(page - 1)}>Previous</button>
        <span style={{ margin: "0 10px" }}>Page {page} / {Math.ceil(filtered.length / pageSize)}</span>
        <button disabled={page >= Math.ceil(filtered.length / pageSize)} onClick={() => setPage(page + 1)}>Next</button>
      </div>
    </div>
  );
};

export default RejectedTasksReact;
