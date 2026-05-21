import React, { useEffect, useMemo, useState } from "react";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import { useHistory } from 'react-router-dom';
type GenericTask = any;

interface Props {
  context?: any; // SPFx this.context
}

const EvidenceDashboard: React.FC<ITaskManagmentAbgProps> = (props: ITaskManagmentAbgProps) => {
  const [items, setItems] = useState<GenericTask[]>([]);
  const [loading, setLoading] = useState<boolean>(true);

  // Filters: columnKey -> selected value
  const [filters, setFilters] = useState<Record<string, string>>({});

  // Sorting
  const [sortConfig, setSortConfig] = useState<{ key: string | null; direction: "ascending" | "descending" | null }>({
    key: null,
    direction: null
  });

  // Pagination
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [pageSize, setPageSize] = useState<number>(25);
  const History = useHistory()
  const columns = [
    { key: "ActionType", label: "Action Type" },
    { key: "ActionSubType", label: "Action Subtype" },
    { key: "ParticularsAndDetails", label: "Particulars and Details" },
    { key: "ActionDescription", label: "Action Description" },
    { key: "RelatedStandard", label: "Related Standard" }, // lookup => RelatedStandard.Standard
    { key: "TypeOfAction", label: "Type Of Action" },     // lookup => TypeOfAction.TypeOfAction
    { key: "ActionOwner", label: "Action Owner" }         // lookup => ActionOwner.Title
    // then View Attachments, Action Edit, hidden ID
  ];

  useEffect(() => {
    loadData();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const getWebAbsoluteUrl = () => {
    if (props.context.pageContext.web.absoluteUrl) {
      return props.context.pageContext.web.absoluteUrl;
    }
  };

  const getUserId = () => {
    if (props.context.pageContext.legacyPageContext) {
      return props.context.pageContext.legacyPageContext.userId;
    }
    return "";
  };

  const loadData = async () => {
    try {
      setLoading(true);

      const webUrl = getWebAbsoluteUrl();
      const userId = getUserId();

      // Keep same $select / $expand as original but avoid '*' — list internal names used in your markup
      // Include AttachmentFiles expand to get attachments array
      const query =
        `${webUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items` +
        "?$select=ID,ParticularsAndDetails,ActionDescription,ActionMasterStatus,TaskOwnerStatus,Priority,ParticularsAndDetails,ActionOwnerComments,ActionType/ActionType,ActionSubType/ActionSubType,RelatedStandard/Standard,TypeOfAction/TypeOfAction,ActionOwner/Title,AttachmentFiles" +
        "&$expand=ActionType,ActionSubType,RelatedStandard,TypeOfAction,ActionOwner,AttachmentFiles" +
        "&$filter=  TaskOwnerStatus eq 'Completed' and (TaskOwner eq '" + userId + "')"
      "&$top=5000";

      // Note: original code sometimes used filters; keep fetch broad and do client-side filtering/searching as needed
      const res = await fetch(query, {
        headers: {
          Accept: "application/json;odata=verbose"
        }
      });

      const json = await res.json();
      const results = json?.d?.results ?? [];

      // debug: log deferred fields so we can catch incorrect internal names
      results.forEach((it: any, idx: number) => {
        Object.keys(it).forEach((k) => {
          if (it[k] && typeof it[k] === "object" && it[k].__deferred) {
            // eslint-disable-next-line no-console
            console.error(`Deferred object in field "${k}" (row ${idx + 1}):`, it[k]);
          }
        });
      });

      setItems(results);
    } catch (err) {
      // eslint-disable-next-line no-console
      console.error("Error fetching GenericTasks:", err);
      setItems([]);
    } finally {
      setLoading(false);
    }
  };

  // Safe getter for fields (handles lookups and attachments)
  const getValue = (item: any, key: string) => {
    if (!item) return "";
    switch (key) {
      case "ActionType":
        return item.ActionType?.ActionType ?? "";
      case "ActionSubType":
        return item.ActionSubType?.ActionSubType ?? "";
      case "RelatedStandard":
        return item.RelatedStandard?.Standard ?? "";
      case "TypeOfAction":
        return item.TypeOfAction?.TypeOfAction ?? "";
      case "ActionOwner":
        return item.ActionOwner?.Title ?? "";
      case "TargetDate":
        return item.TargetDate ? formatDate(item.TargetDate) : "";
      default:
        return item[key] ?? "";
    }
  };

  const formatDate = (d: string | Date) => {
    try {
      const dt = new Date(d);
      if (isNaN(dt.getTime())) return "";
      const dd = dt.getDate().toString().padStart(2, "0");
      const mm = String(dt.getMonth() + 1).padStart(2, "0");
      const yyyy = dt.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    } catch {
      return "";
    }
  };

  // Sorting
  const requestSort = (key: string) => {
    let direction: "ascending" | "descending" = "ascending";
    if (sortConfig.key === key && sortConfig.direction === "ascending") {
      direction = "descending";
    }
    setSortConfig({ key, direction });
  };

  const sortedFilteredData = useMemo(() => {
    let data = [...items];

    // Apply client-side filters
    Object.entries(filters).forEach(([k, v]) => {
      if (v && v.length > 0) {
        data = data.filter((it) => {
          const val = (getValue(it, k) ?? "").toString();
          return val === v;
        });
      }
    });

    // Sorting
    if (sortConfig.key) {
      const key = sortConfig.key;
      data.sort((a: any, b: any) => {
        const aVal = (getValue(a, key) ?? "").toString();
        const bVal = (getValue(b, key) ?? "").toString();
        if (aVal < bVal) return sortConfig.direction === "ascending" ? -1 : 1;
        if (aVal > bVal) return sortConfig.direction === "ascending" ? 1 : -1;
        return 0;
      });
    }

    return data;
  }, [items, filters, sortConfig]);

  // Pagination derived values
  const totalPages = Math.max(1, Math.ceil(sortedFilteredData.length / pageSize));
  const pagedData = useMemo(() => {
    const start = (currentPage - 1) * pageSize;
    return sortedFilteredData.slice(start, start + pageSize);
  }, [sortedFilteredData, currentPage, pageSize]);

  // Build unique select options for each column (based on all items)
  const columnOptions = useMemo(() => {
    const opts: Record<string, string[]> = {};
    columns.forEach((col) => {
      const set = new Set<string>();
      items.forEach((it) => {
        const val = (getValue(it, col.key) ?? "").toString();
        if (val !== "") set.add(val);
      });
      opts[col.key] = Array.from(set).sort();
    });
    return opts;
  }, [items]);

  // Handlers for attachments and edit navigation (match original URLs)
  const handleViewAttachments = (id: number | string) => {
    // const url =
    //   "/sites/TrainingManagement/UH/ApplicationPages/ABG/TaskManagement/CustomeForms/Forms/AttachmentViewFormTo.aspx?TaskID=" +
    //   id +
    //   "&source=/sites/TrainingManagement/uh/ApplicationPages/ABG/TaskManagement/DataTable/TaskDashBoard.aspx";
    // window.location.href = url;
    History.push(`/TaskManagmentViewAttachment/TaskID=${id}/source=TaskOwner`)
  };

  const handleEditEvidence = (id: number | string) => {
    // const url =
    //   "/sites/TrainingManagement/UH/ApplicationPages/ABG/TaskManagement/EvidenceEditFormTO.aspx?TaskID=" +
    //   id +
    //   "&source=/sites/TrainingManagement/UH/ApplicationPages/ABG/TaskManagement/DataTable/TaskDashBoard.aspx";
    // window.location.href = url;
    History.push(`/TMEditForm/TaskID=${id}/source=TaskOwner`)
  };

  const renderSortIcon = (colKey: string) => {
    if (sortConfig.key !== colKey) return null;
    return sortConfig.direction === "ascending" ? " ▲" : " ▼";
  };

  return (
    <div style={{ width: "100%" }} className="evidence-dashboard">
      <style>
        {`
          .evidence-dashboard table thead th { text-align:center; cursor:pointer; }
          .evidence-dashboard table tbody td { text-align:center; vertical-align: middle; }
          .evidence-dashboard .filters-row select { border-radius:6px; width:100%; }
          .small-action-img { width:20px; height:20px; }
          .top-controls { display:flex; justify-content:space-between; align-items:center; margin-bottom:10px; }
        `}
      </style>

      {loading ? (
        <div style={{ padding: 20, textAlign: "center" }}>
          <b>Loading...</b>
          <br />
          <span className="spinner-border" role="status" />
        </div>
      ) : (
        <>
          {/* Top controls */}
          <div className="top-controls p-2">
            <div>
              <strong>Total:</strong> {sortedFilteredData.length}
            </div>

            <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
              <label style={{ marginBottom: 0 }}>Rows:</label>
              <select
                className="form-control"
                value={pageSize}
                onChange={(e) => {
                  setPageSize(Number(e.target.value));
                  setCurrentPage(1);
                }}
                style={{ width: 110 }}
              >
                <option value={25}>25</option>
                <option value={50}>50</option>
                <option value={100}>100</option>
                <option value={500}>500</option>
              </select>
            </div>
          </div>

          <table className="glass-table2 table table-hover" style={{ width: "100%" }}>
            <thead>
              <tr>
                {columns.map((col) => (
                  <th key={col.key} onClick={() => requestSort(col.key)}>
                    {col.label}
                    <span>{renderSortIcon(col.key)}</span>
                  </th>
                ))}
                <th>View Attachments</th>
                <th>Action Edit</th>
                <th style={{ display: "none" }}>ID</th>
              </tr>

              {/* Filters row */}
              <tr className="filters-row">
                {columns.map((col) => (
                  <td key={col.key}>
                    <select
                      className="form-control"
                      value={filters[col.key] ?? ""}
                      onChange={(e) => {
                        setCurrentPage(1);
                        setFilters((prev) => ({ ...prev, [col.key]: e.target.value }));
                      }}
                    >
                      <option value="">-No Filter-</option>
                      {columnOptions[col.key]?.map((opt) => (
                        <option key={opt} value={opt}>
                          {opt}
                        </option>
                      ))}
                    </select>
                  </td>
                ))}

                <td>
                  {/* attachment filter not needed; leave blank or keep a placeholder select if desired */}
                </td>
                <td />
                <td style={{ display: "none" }} />
              </tr>
            </thead>

            <tbody>
              {pagedData.length === 0 ? (
                <tr>
                  <td colSpan={columns.length + 3} style={{ textAlign: "center", padding: 30 }}>
                    No records found
                  </td>
                </tr>
              ) : (
                pagedData.map((row) => {
                  // attachments count safe access
                  const attachmentsCount = Array.isArray(row.AttachmentFiles?.results) ? row.AttachmentFiles.results.length : 0;

                  return (
                    <tr key={row.ID}>
                      {columns.map((col) => (
                        <td key={`${col.key}_${row.ID}`}>{getValue(row, col.key)}</td>
                      ))}

                      <td>
                        <a
                          href="#"
                          onClick={(ev) => {
                            ev.preventDefault();
                            handleViewAttachments(row.ID);
                          }}
                          title={attachmentsCount > 0 ? `View ${attachmentsCount} attachment(s)` : "View Attachments"}
                        >
                          {attachmentsCount > 0 ? (
                            <img
                              src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/View-icon1.png"
                              height="20"
                              width="20"
                              style={{ cursor: "pointer" }}
                            />
                          ) : (
                            // if no attachment, either show empty or a faded icon (keeping markup similar to original)
                            // <img className="small-action-img" src="/sites/TrainingManagement/Vilayat/SiteAssets/Icons/View-icon1.png" style={{ opacity: 0.2 }} alt="No Attachments" />
                            <img
                              src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/View-icon1.png"
                              height="20"
                              width="20"
                              style={{ cursor: "pointer", opacity: 0.2 }}
                            />
                          )}
                        </a>
                      </td>

                      <td>
                        <a
                          href="#"
                          onClick={(ev) => {
                            ev.preventDefault();
                            handleEditEvidence(row.ID);
                          }}
                        >
                          <img
                            src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/Edit-icon.png"
                            height="20"
                            width="20"
                            style={{ cursor: "pointer" }}
                          />
                        </a>
                      </td>

                      <td style={{ display: "none" }}>{row.ID}</td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>

          {/* Pagination controls */}
          <div style={{ display: "flex", justifyContent: "center", alignItems: "center", gap: 12 }}>
            <button
              className="btn btn-primary"
              disabled={currentPage <= 1}
              onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
            >
              Previous
            </button>

            <span>
              Page <b>{currentPage}</b> of <b>{totalPages}</b>
            </span>

            <button
              className="btn btn-primary"
              disabled={currentPage >= totalPages}
              onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
            >
              Next
            </button>
          </div>
        </>
      )}
    </div>
  );
};

export default EvidenceDashboard;
