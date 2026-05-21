import React, { useEffect, useMemo, useState } from "react";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import { useHistory } from 'react-router-dom';
type GenericTask = any; // replace with a stricter type if you want

interface Props {
  // For SPFx: pass context as props.context
  context: any;
}

const RejectedTasksDashboard: React.FC<ITaskManagmentAbgProps> = (props: ITaskManagmentAbgProps) => {
  const History = useHistory()
  const [items, setItems] = useState<GenericTask[]>([]);
  const [loading, setLoading] = useState<boolean>(true);

  // Filters: map columnKey -> selectedValue
  const [filters, setFilters] = useState<Record<string, string>>({});

  // Sorting
  const [sortConfig, setSortConfig] = useState<{ key: string | null; direction: "ascending" | "descending" | null }>({
    key: null,
    direction: null
  });

  // Pagination
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [pageSize, setPageSize] = useState<number>(25);

  // Columns in order (match your original)
  const columns = [
    { key: "ActionType", label: "Action Type" },              // lookup -> ActionType.ActionType
    { key: "ActionSubType", label: "Action Subtype" },       // lookup -> ActionSubType.ActionSubType
    { key: "ActionDescription", label: "Action Description" },
    { key: "RelatedStandard", label: "Related Standard" },   // lookup -> RelatedStandard.Standard
    { key: "TypeOfAction", label: "Type of Action" },        // lookup -> TypeOfAction.TypeOfAction
    { key: "ActionOwner", label: "Action Owner" },           // lookup -> ActionOwner.Title
    { key: "ActionOwnerComments", label: "Action Owner Comments" },
    { key: "Priority", label: "Priority" },
    { key: "TaskDescription", label: "Task Description" },
    { key: "TargetDate", label: "Target Date" },
    { key: "ActionOwnerStatus", label: "Action Owner Status" },
    { key: "ActionMasterStatus", label: "Action Master Status" },
    // Edit, View, ID (ID is hidden)
  ];

  useEffect(() => {
    loadData();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const loadData = async () => {
    try {
      setLoading(true);
      const userId = props.context.pageContext.legacyPageContext.userId;

      // NOTE: filter parentheses to correctly apply 'or' then 'and'
      const query =
        (props.context.pageContext.web.absoluteUrl) +
        "/_api/web/lists/GetByTitle('GenericTasks')/Items" +
        "?$select=ID,ParticularsAndDetails,ActionDescription,TaskDescription,Priority,TargetDate," +
        "ActionOwnerComments,ActionOwnerStatus,ActionMasterStatus," +
        "ActionType/ActionType,ActionSubType/ActionSubType,RelatedStandard/Standard," +
        "TypeOfAction/TypeOfAction,ActionOwner/Title" +
        "&$expand=ActionType,ActionSubType,RelatedStandard,TypeOfAction,ActionOwner" +
        "&$filter=((ActionOwnerStatus eq 'Rejected') or (ActionMasterStatus eq 'Rejected')) and (TaskOwner eq '" + userId + "')&$top=5000";

      const res = await fetch(query, {
        headers: {
          Accept: "application/json;odata=verbose"
        }
      });
      const json = await res.json();
      const results = json?.d?.results ?? [];

      // Debug: detect any deferred objects (will help if something still uses wrong internal name)
      results.forEach((it: any, idx: number) => {
        Object.keys(it).forEach((k) => {
          if (it[k] && typeof it[k] === "object" && it[k].__deferred) {
            // log details for debugging
            // eslint-disable-next-line no-console
            console.error(`Deferred object in field "${k}" (row ${idx + 1}):`, it[k]);
          }
        });
      });

      setItems(results);
    } catch (err) {
      // eslint-disable-next-line no-console
      console.error("Error loading GenericTasks:", err);
      setItems([]);
    } finally {
      setLoading(false);
    }
  };

  // Helper: get value for complex/lookup fields in a safe way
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
        // direct property fallback (strings, numbers)
        return item[key] ?? "";
    }
  };

  // Format date dd/mm/yyyy
  const formatDate = (d: string | Date) => {
    try {
      const dt = new Date(d);
      if (isNaN(dt.getTime())) return "";
      const dd = dt.getDate().toString().padStart(2, "0");
      const mm = (dt.getMonth() + 1).toString().padStart(2, "0");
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

    // Filters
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

  // Pagination
  const totalPages = Math.max(1, Math.ceil(sortedFilteredData.length / pageSize));
  const pagedData = useMemo(() => {
    const start = (currentPage - 1) * pageSize;
    return sortedFilteredData.slice(start, start + pageSize);
  }, [sortedFilteredData, currentPage, pageSize]);

  // Build unique select options for each column (from full items, not paged)
  const columnOptions = useMemo(() => {
    const opts: Record<string, string[]> = {};
    columns.forEach((col) => {
      const set = new Set<string>();
      items.forEach((it) => {
        const v = (getValue(it, col.key) ?? "").toString();
        if (v !== "") set.add(v);
      });
      opts[col.key] = Array.from(set).sort();
    });
    return opts;
  }, [items]); // rebuild when items change

  // Handlers
  const onFilterChange = (colKey: string, value: string) => {
    setCurrentPage(1);
    setFilters((prev) => ({ ...prev, [colKey]: value }));
  };

  const onPageSizeChange = (n: number) => {
    setPageSize(n);
    setCurrentPage(1);
  };

  // Edit and View URLs (match original)
  const handleEdit = (id: number | string) => {
    const base = props.context.pageContext.web.absoluteUrl;
    // original URL:
    // const url =
    //   "/sites/TrainingManagement/UH/ApplicationPages/ABG/TaskManagement/GenericTasksEditForm.aspx?TaskID=" +
    //   id +
    //   "&source=/sites/TrainingManagement/UH/ApplicationPages/ABG/TaskManagement/DataTable/TaskDashBoard.aspx";
    // window.location.href = url;
    History.push(`/ActionOwnerEdit/ItemId=${id}/source=TaskOwner`)
  };

  const handleView = (id: number | string) => {
    // const url =
    //   "/sites/TrainingManagement/UH/ApplicationPages/ABG/TaskManagement/CustomeForms/Forms/TMViewForm.aspx?TMViewID=" +
    //   id +
    //   "&source=/sites/TrainingManagement/UH/ApplicationPages/ABG/TaskManagement/DataTable/TaskDashboard.aspx";
    // window.location.href = url;
    History.push(`/TMViewForm/TMViewID=${id}/source=TaskOwner`)
  };

  // Small UI helpers
  const renderSortIcon = (colKey: string) => {
    if (sortConfig.key !== colKey) return null;
    return sortConfig.direction === "ascending" ? " ▲" : " ▼";
  };

  return (
    <div className="rejected-tasks-dashboard" style={{ width: "100%" }}>
      {/* Include bootstrap classes (your page already loads bootstrap in original) */}
      <style>{`
        .rejected-tasks-dashboard table thead th { text-align: center; cursor: pointer; }
        .rejected-tasks-dashboard table tbody td { text-align: center; vertical-align: middle; }
        .filters-row select { border-radius: 6px; width: 100%; }
        .small-action-img { width:20px; height:20px; }
        .top-controls { display:flex; justify-content:space-between; align-items:center; margin-bottom:10px; }
      `}</style>

      {loading ? (
        <div style={{ padding: 20, textAlign: "center" }}>
          <b>Loading...</b>
          <br />
          <span className="spinner-border" role="status" />
        </div>
      ) : (
        <>
          {/* top controls: page size & row count */}
          <div className="top-controls p-2">
            <div>
              <strong>Total:</strong> {sortedFilteredData.length}
            </div>

            <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
              <label style={{ marginBottom: 0 }}>Rows:</label>
              <select
                className="form-control"
                value={pageSize}
                onChange={(e) => onPageSizeChange(Number(e.target.value))}
                style={{ width: 110 }}
              >
                <option value={10}>10</option>
                <option value={25}>25</option>
                <option value={50}>50</option>
                <option value={100}>100</option>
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
                <th>Edit</th>
                <th>View</th>
                <th style={{ display: "none" }}>ID</th>
              </tr>

              {/* filters row */}
              <tr className="filters-row">
                {columns.map((col) => (
                  <td key={col.key}>
                    <select
                      className="form-control"
                      value={filters[col.key] ?? ""}
                      onChange={(e) => onFilterChange(col.key, e.target.value)}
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
                <td />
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
                pagedData.map((row) => (
                  <tr key={row.ID}>
                    {columns.map((col) => (
                      <td key={col.key + "_" + row.ID}>{getValue(row, col.key)}</td>
                    ))}

                    <td>
                      <a
                        href="#"
                        onClick={(ev) => {
                          ev.preventDefault();
                          handleEdit(row.ID);
                        }}
                        title="Edit"
                      >
                        <img
                          src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/Edit-icon.png"
                          height="20"
                          width="20"
                          style={{ cursor: "pointer" }}
                        />
                      </a>
                    </td>

                    <td>
                      <a
                        href="#"
                        onClick={(ev) => {
                          ev.preventDefault();
                          handleView(row.ID);
                        }}
                        title="View"
                      >
                        <img
                          src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/View-icon1.png"
                          height="20"
                          width="20"
                          style={{ cursor: "pointer" }}
                        />
                      </a>
                    </td>

                    {/* hidden ID */}
                    <td style={{ display: "none" }}>{row.ID}</td>
                  </tr>
                ))
              )}
            </tbody>
          </table>

          {/* pagination controls */}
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

export default RejectedTasksDashboard;
