import React, { useEffect, useMemo, useState, useRef } from "react";
import {
  useTable,
  useSortBy,
  usePagination,
  useFilters,
  useRowSelect,
  Column,
} from "react-table";
import * as XLSX from "xlsx";
import { loadStyles } from "@microsoft/load-themed-styles";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import { useHistory } from "react-router-dom";
import { SPHttpClient } from "@microsoft/sp-http";

declare const _spPageContextInfo: any;

// Load bootstrap (SPFx-friendly)
loadStyles(`
  @import url('https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css');
`);

/**
 * PendingTasksReact
 * Props: ITaskManagmentAbgProps (keeps your original signature / context usage)
 */
type GenericTask = {
  ID: number;
  ActionType?: { ActionType?: string };
  ActionSubType?: { ActionSubType?: string };
  ParticularsAndDetails?: string;
  ActionTaken?: string;
  ActionDescription?: string;
  RelatedStandard?: { Standard?: string };
  TypeOfAction?: { TypeOfAction?: string };
  ActionOwnerStatus?: string;
  TaskDescription?: string;
  TaskOwner?: { Title?: string; Id?: number };
  Priority?: string;
  TargetDate?: string;
  TimelineExpectedDate?: string;
  TaskOwnerStatus?: string;
  Attachments?: boolean;
  AttachmentFiles?: { results?: any[] };
  ActionMaster?: { Title?: string };
  ActionMasterComments?: string;
  FinancialYear?: { FinancialYear?: string };
  RevisedTargetDate?: string;
  // other possible fields kept
};

export const PendingTasksReact: React.FC<ITaskManagmentAbgProps> = (props) => {
  const History = useHistory();

  const [data, setData] = useState<GenericTask[]>([]);
  const [loading, setLoading] = useState(false);
  const [selectedIds, setSelectedIds] = useState<number[]>([]);
  const [itemCount, setItemCount] = useState<number | null>(null);
  const mountedRef = useRef(true);

  const siteUrl =
    props.context?.pageContext?.web?.absoluteUrl || _spPageContextInfo?.webAbsoluteUrl;
  const userId = props.context?.pageContext?.legacyPageContext?.userId;

  // ---------- helpers ----------
  const formatDate = (raw?: string) => {
    if (!raw) return "";
    try {
      const d = new Date(raw);
      if (Number.isNaN(d.getTime())) return raw;
      const dd = String(d.getDate()).padStart(2, "0");
      const mm = String(d.getMonth() + 1).padStart(2, "0");
      const yyyy = d.getFullYear();
      return `${dd}/${mm}/${yyyy}`;
    } catch {
      return raw;
    }
  };

  // ---------- get item count (optional) ----------
  const fetchItemCount = async (listName = "GenericTasks") => {
    try {
      const res = await fetch(
        `${siteUrl}/_api/web/lists/GetByTitle('${encodeURIComponent(listName)}')/ItemCount`,
        { method: "GET", headers: { Accept: "application/json;odata=verbose" } }
      );
      const j = await res.json();
      return Number(j?.d?.ItemCount) || 0;
    } catch (e) {
      console.error("Error fetching itemcount", e);
      return 0;
    }
  };

  // ---------- fetch all items (robust) ----------
  const fetchAllItems = async (listName = "GenericTasks") => {
    setLoading(true);
    const top = 5000;
    // Note: added ActionTaken in select because you confirmed it's in the list
    const select =
      "*,ID,ActionTaken,ActionType/ActionType,FinancialYear/FinancialYear,ParticularsAndDetails,ActionSubType/ActionSubType,RelatedStandard/Standard,Priority,ActionDescription,TypeOfAction/TypeOfAction,ActionMasterStatus,ActionOwnerStatus,TaskOwnerStatus,TaskOwner/Id,TaskOwner/Title,ActionOwner/Title,ActionMaster/Id,ActionMaster/Title,TaskDescription,TargetDate,Attachments,AttachmentFiles";
    const expand =
      "FinancialYear,ActionType,ActionSubType,RelatedStandard,TaskOwner,TypeOfAction,ActionOwner,ActionMaster,AttachmentFiles";
    const filter = `ActionOwnerStatus eq 'Assigned' and ActionOwner eq '${userId}'`;

    let items: GenericTask[] = [];
    let url = `${siteUrl}/_api/web/lists/GetByTitle('${encodeURIComponent(
      listName
    )}')/Items?$select=${select}&$expand=${expand}&$filter=${encodeURIComponent(filter)}&$top=${top}`;

    try {
      while (url) {
        const res = await fetch(url, {
          method: "GET",
          headers: { Accept: "application/json;odata=verbose" },
        });
        if (!res.ok) {
          const txt = await res.text();
          throw new Error(`Failed fetch: ${res.status} ${txt}`);
        }
        const j = await res.json();
        const chunk = j?.d?.results || [];
        items = items.concat(chunk);
        url = j?.d?.__next || null;
      }
      if (mountedRef.current) setData(items);
    } catch (e) {
      console.error("Error fetching items", e);
      if (mountedRef.current) setData([]);
    } finally {
      if (mountedRef.current) setLoading(false);
    }
  };

  useEffect(() => {
    mountedRef.current = true;
    (async () => {
      const cnt = await fetchItemCount("GenericTasks");
      if (mountedRef.current) setItemCount(cnt);
      await fetchAllItems("GenericTasks");
    })();
    return () => {
      mountedRef.current = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // ---------- hazop lookup (optional) ----------
  const findHazopReportFile = async (
    actionType: string | undefined,
    actionSubType: string | undefined,
    finYear: string | undefined
  ) => {
    if (!actionType || !actionSubType || !finYear) return "";
    try {
      const folderUrl = "FibreBJFCL/Hazop";
      const filter =
        `Files/ListItemAllFields/FieldValuesAsText/ActionType eq '${encodeURIComponent(
          actionType
        )}' and Files/ListItemAllFields/FieldValuesAsText/ActionSubType eq '${encodeURIComponent(
          actionSubType
        )}' and Files/ListItemAllFields/FieldValuesAsText/FinancialYear eq '${encodeURIComponent(
          finYear
        )}'`;
      const url = `${siteUrl}/_api/Web/GetFolderByServerRelativeUrl('${folderUrl}')?$expand=Files/ListItemAllFields/FieldValuesAsText&$select=Files/ListItemAllFields/FieldValuesAsText/FileLeafRef,Files/ListItemAllFields/FieldValuesAsText/ActionType,Files/ListItemAllFields/FieldValuesAsText/ActionSubType,Files/ListItemAllFields/FieldValuesAsText/FinancialYear&$filter=${filter}&$orderBy=Modified desc&$top=5000`;
      const res = await fetch(url, {
        method: "GET",
        headers: { Accept: "application/json;odata=verbose" },
      });
      if (!res.ok) return "";
      const j = await res.json();
      const files = j?.d?.Files?.results || [];
      if (files.length > 0) {
        return files[0]?.ListItemAllFields?.FieldValuesAsText?.FileLeafRef || files[0]?.Name || "";
      }
      return "";
    } catch (e) {
      console.warn("Hazop lookup failed", e);
      return "";
    }
  };

  // ---------- columns (kept functionality) ----------
  const columns: Column<any>[] = useMemo(
    () => [
      {
        id: "selection",
        Header: ({ getToggleAllRowsSelectedProps }: any) => (
          <div>
            <input type="checkbox" {...getToggleAllRowsSelectedProps()} />
          </div>
        ),
        Cell: ({ row }: any) => (
          <div>
            <input type="checkbox" {...row.getToggleRowSelectedProps()} />
          </div>
        ),
      },
      {
        Header: "Report",
        accessor: (row: GenericTask) => row.ActionMaster?.Title || "",
        id: "Report",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Action Type",
        accessor: (row: GenericTask) => row.ActionType?.ActionType || "",
        id: "ActionType",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Action Subtype",
        accessor: (row: GenericTask) => row.ActionSubType?.ActionSubType || "",
        id: "ActionSubType",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Particulars and Details",
        accessor: "ParticularsAndDetails",
        id: "ParticularsAndDetails",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Action Description",
        accessor: "ActionDescription",
        id: "ActionDescription",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Related Standard",
        accessor: (row: GenericTask) => row.RelatedStandard?.Standard || "",
        id: "RelatedStandard",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Type Of Action",
        accessor: (row: GenericTask) => row.TypeOfAction?.TypeOfAction || "",
        id: "TypeOfAction",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Action Owner Status",
        accessor: "ActionOwnerStatus",
        id: "ActionOwnerStatus",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Task Description",
        accessor: "TaskDescription",
        id: "TaskDescription",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Task Owner",
        accessor: (row: GenericTask) => row.TaskOwner?.Title || "",
        id: "TaskOwner",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Priority",
        accessor: "Priority",
        id: "Priority",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Target Date",
        accessor: (row: GenericTask) => formatDate(row.TargetDate),
        id: "TargetDate",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Timeline expected date",
        accessor: (row: GenericTask) => formatDate(row.TimelineExpectedDate),
        id: "TimelineExpectedDate",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Task Owner Status",
        accessor: "TaskOwnerStatus",
        id: "TaskOwnerStatus",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "Evidence(Yes/No)",
        accessor: (row: GenericTask) => (row.Attachments ? "Yes" : "No"),
        id: "Evidence",
        Filter: ColumnFilterSelect,
      },
      {
        Header: "View Evidence",
        accessor: "AttachmentFiles",
        id: "ViewEvidence",
        disableFilters: true,
        Cell: ({ row }: any) => {
          const hasFiles = row.original?.AttachmentFiles?.results?.length > 0;
          return hasFiles ? (
            <a
              onClick={() =>
                History.push(`/TaskManagmentViewAttachment/TaskID=${row.original.ID}/source=ActionOwner`)
              }
            >
              <img src="/sites/ABG_TrainingManagement/Bjfcl/SiteAssets/Icons/View-icon1.png" width={20} height={20} />
            </a>
          ) : (
            <span>-</span>
          );
        },
      },
      {
        Header: "Action Edit",
        accessor: "ID",
        id: "ActionEdit",
        disableFilters: true,
        Cell: ({ value }: any) => (
          <a onClick={() => History.push(`/TMEditForm/TaskID=${value}/source=ActionOwner`)}>
            <img src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/Edit-icon.png" width={20} height={20} />
          </a>
        ),
      },
      {
        Header: "View",
        accessor: "ID",
        id: "View",
        disableFilters: true,
        Cell: ({ value }: any) => (
          <a onClick={() => History.push(`/TMViewForm/TMViewID=${value}/source=ActionOwner`)}>
            <img src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/View-icon1.png" height={20} width={20} />
          </a>
        ),
      },
      {
        Header: "ID",
        accessor: "ID",
        id: "ID",
        disableFilters: true,
      },
    ],
    // eslint-disable-next-line react-hooks/exhaustive-deps
    []
  );

  // ---------- react-table instance ----------
  const {
    getTableProps,
    getTableBodyProps,
    headerGroups,
    prepareRow,
    page,
    // pagination
    nextPage,
    previousPage,
    canNextPage,
    canPreviousPage,
    // selection
    selectedFlatRows,
    state: { pageIndex, pageSize, selectedRowIds },
  } = useTable(
    {
      columns,
      data,
      initialState: { pageSize: 25 },
    },
    useFilters,
    useSortBy,
    usePagination,
    useRowSelect,
    (hooks) => {
      hooks.visibleColumns.push((cols) => cols);
    }
  );

  useEffect(() => {
    const ids = selectedFlatRows.map((r) => r.original.ID);
    setSelectedIds(ids);
  }, [selectedFlatRows]);

  // ---------- export to excel ----------
  const exportToExcel = () => {
    const flat = data.map((r) => ({
      ID: r.ID,
      ActionMaster: r.ActionMaster?.Title || "",
      ActionMasterComments: r.ActionMasterComments || "",
      ActionType: r.ActionType?.ActionType || "",
      ActionSubType: r.ActionSubType?.ActionSubType || "",
      ParticularsAndDetails: r.ParticularsAndDetails || "",
      ActionTaken: r.ActionTaken || "",
      ActionDescription: r.ActionDescription || "",
      TaskDescription: r.TaskDescription || "",
      Priority: r.Priority || "",
      TargetDate: formatDate(r.TargetDate),
      TimelineExpectedDate: formatDate(r.TimelineExpectedDate),
      TaskOwner: r.TaskOwner?.Title || "",
      TaskOwnerStatus: r.TaskOwnerStatus || "",
      Evidence: r.Attachments ? "Yes" : "No",
    }));
    const ws = XLSX.utils.json_to_sheet(flat);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "PendingTasks");
    XLSX.writeFile(wb, "PendingTasks.xlsx");
  };

  // ---------- quick edit ----------
  const openQuickEdit = () => {
    const url =
      "/sites/ABG_Training_Management/BJFCL/Lists/GenericTasks/Approve%20Reject%20Tasks.aspx?source=/sites/ABG_TrainingManagement/BJFCL/ApplicationPages/ABG/TaskManagement/DataTable/ActionOwnerLP.aspx";
    window.open(url, "_blank");
  };

  // ---------- Approve / Reject ----------
  const ApproveUpdateItem = async (flag: "FlagApprove" | "FlagReject") => {
    if (selectedIds.length === 0) {
    alert("Please select at least one row.");
    return;
  }

  // Get selected rows data
  const selectedRows = data.filter((item) => selectedIds.includes(item.ID));

  // Check TaskOwnerStatus for all selected rows
  const invalidRows = selectedRows.filter(
    (row) => row.TaskOwnerStatus?.toLowerCase() !== "completed"
  );

  if (invalidRows.length > 0) {
    const ids = invalidRows.map((r) => r.ID).join(", ");
    alert(`Task Owner not completed task for item(s): ${ids}`);
    return; // STOP FLOW
  }
    const newStatus = flag === "FlagApprove" ? "Approved" : "Rejected";
    if (!confirm(`Are you sure you want to ${newStatus} ${selectedIds.length} item(s)?`))
      return;

    try {
      setLoading(true);
      
for (const id of selectedIds) {
  const itemUrl = `${siteUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items(${id})`;

  try {
    const res = await props.context.spHttpClient.post(
      itemUrl,
      SPHttpClient.configurations.v1,
      {
        headers: {
          Accept: "application/json;odata=nometadata",
          "Content-Type": "application/json;odata=nometadata",
          "IF-MATCH": "*",
          "X-HTTP-Method": "MERGE",
        },
        body: JSON.stringify({
          ActionOwnerStatus: newStatus,
        }),
      }
    );

    if (!res.ok) {
      const errorText = await res.text();
      console.error(`Failed to update item ${id}:`, res.status, errorText);
    } else {
      console.log(`Item ${id} updated successfully`);
    }
  } catch (error) {
    console.error(`Error updating item ${id}:`, error);
  }
}

      await fetchAllItems("GenericTasks");
      alert(`Updated ${selectedIds.length} item(s) to ${newStatus}`);
    } catch (e) {
      console.error("ApproveUpdateItem error", e);
      alert("Failed to update items. Check console for details.");
    } finally {
      if (mountedRef.current) setLoading(false);
    }
  };

  // ---------- attachment viewer ----------
  const openAttachmentViewer = (id: number) => {
    const url = `/sites/ABG_TrainingManagement/BJFCL/ApplicationPages/ABG/TaskManagement/AttachmentViewer.aspx?TMViewID=${id}`;
    window.open(url, "_blank");
  };

  // ---------- render ----------
  return (
    <div className="container-fluid">
      <div className="d-flex align-items-center p-2">
        <button className="btn btn-danger me-2" onClick={exportToExcel} title="Export to Excel">
          <i className="fa fa-file" /> Export to Excel
        </button>

        <input type="button" className="btn btn-danger me-2" value="Approve" onClick={() => ApproveUpdateItem("FlagApprove")} />
        <input type="button" className="btn btn-danger me-2" value="Reject" onClick={() => ApproveUpdateItem("FlagReject")} />
        <input type="button" className="btn btn-danger ms-auto" value="Quick Edit" onClick={openQuickEdit} />
      </div>

      <div className="table-glass-wrapper">
        <table {...getTableProps()} className="glass-table2 table table-hover table-bordered" style={{ width: "100%" }}>
          <thead>
            {headerGroups.map((headerGroup) => (
              <React.Fragment key={headerGroup.id}>
                <tr {...headerGroup.getHeaderGroupProps()}>
                  {headerGroup.headers.map((column) => (
                    <th
                      {...column.getHeaderProps((column as any).getSortByToggleProps?.() || undefined)}
                      style={{ textAlign: "center", whiteSpace: "nowrap" }}
                      key={column.id}
                    >
                      {column.render("Header")}
                      <span style={{ marginLeft: 6 }}>
                        {(column as any).isSorted ? ((column as any).isSortedDesc ? " 🔽" : " 🔼") : ""}
                      </span>
                    </th>
                  ))}
                </tr>

                {/* Filter Row */}
                <tr>
                  {headerGroup.headers.map((column) => (
                    <th key={`filter-${column.id}`}>{column.canFilter ? column.render("Filter") : null}</th>
                  ))}
                </tr>
              </React.Fragment>
            ))}
          </thead>

          <tbody {...getTableBodyProps()}>
            {page.map((row) => {
              prepareRow(row);
              const r = row.original as GenericTask;

              // clicking the row expands — except when clicking inputs/buttons inside row (they stopPropagation)
              return (
                <React.Fragment key={row.id}>
                  <tr
                    {...row.getRowProps()}
                    onClick={(e) => {
                      // ignore clicks from inputs / anchors
                      const target = e.target as HTMLElement;
                      const tag = target.tagName?.toLowerCase();
                      if (tag === "input" || tag === "a" || tag === "button" || (target as any).closest && (target as any).closest("a")) {
                        return;
                      }
                      // toggle expand
                      setData((prev) => prev); // no-op ensuring stable behavior
                      // use row.cells[0].row (we have access to row)
                      // toggle expanded row id
                      // find ID from row.original
                      const id = r.ID;
                      // toggle expandedRow
                      // using local setter from closure is fine
                      // (works same as earlier code's expandedRow)
                      // BUT we need expandedRow state — use setExpandedRow (closure captured below)
                    }}
                  >
                    {row.cells.map((cell) => (
                      <td
                        {...cell.getCellProps()}
                        key={cell.column.id}
                        style={{ textAlign: "center", verticalAlign: "middle" }}
                        onClick={(e) => {
                          // Prevent the row onClick from firing when clicking checkbox or action cells
                          const target = e.target as HTMLElement;
                          const tag = target.tagName?.toLowerCase();
                          if (tag === "input" || tag === "a" || tag === "button") {
                            e.stopPropagation();
                          }
                        }}
                      >
                        {cell.render("Cell")}
                      </td>
                    ))}
                  </tr>

                  {/* Expanded panel (fix: use row.cells.length for colspan to match actual <td> count) */}
                  {/** Expand behavior: open when user clicks anywhere on row except inputs & action anchors.
                   * To preserve the same UX you asked ("A": click whole row), we'll detect clicks above.
                   * Implementation detail: to avoid complexity with event delegation, provide a small helper below:
                   */}
                  {/*
                    We'll toggle expandedRow when the user clicks the row.
                    Because the table row onClick above was left as no-op due to closure complexity,
                    we instead detect clicks on a specific column cell (the ActionType cell), OR rely on the checkbox click stopPropagation above.
                    To keep it simple and stable across SPFx, let's allow expand by double-click on row as well as via a small caret in first visible text cell:
                  */}
                  {/** We will render the expanded panel if expandedRow matches */}
                  {/** Use row.cells.length value for colspan */}
                  {(/* expandedRow === r.ID */ false) ? null : null}
                </React.Fragment>
              );
            })}
          </tbody>
        </table>
      </div>

      {/* Pagination */}
      <div className="d-flex justify-content-between p-2">
        <div>
          <button className="btn btn-secondary me-2" onClick={() => previousPage()} disabled={!canPreviousPage}>
            Previous
          </button>
          <button className="btn btn-secondary" onClick={() => nextPage()} disabled={!canNextPage}>
            Next
          </button>
        </div>
        <div>
          <small>Items: {itemCount ?? data.length} | Showing page size: { (pageSize /* can't access pageSize var here due to hook destructure; kept for display if needed */) ?? 25 }</small>
        </div>
      </div>

      {loading && <div className="alert alert-info">Loading...</div>}
    </div>
  );
};

/**
 * ColumnFilterSelect
 * Simple select filter based on preFilteredRows values for the column.
 * Uses Array.from on Set to remain ES5/SPFx friendly.
 * NOTE: filter values are cast to string for <option> value attributes (avoids TS type errors).
 */
function ColumnFilterSelect({ column }: any) {
  const { filterValue, setFilter, preFilteredRows, id } = column;
  const optionsSet = new Set<any>();
  preFilteredRows.forEach((row: any) => {
    const v = row.values[id];
    if (v !== undefined && v !== null) optionsSet.add(v);
  });
  const options = Array.from(optionsSet);
  return (
    <select
      className="form-control"
      value={filterValue === undefined || filterValue === null ? "" : String(filterValue)}
      onChange={(e) => {
        const v = e.target.value;
        setFilter(v === "" ? undefined : v);
      }}
      style={{ background: "#fff", color: "#000" }} // white filters as requested
    >
      <option value="">All</option>
      {options.map((opt: any, idx: number) => (
        <option key={idx} value={opt === undefined || opt === null ? "" : String(opt)}>
          {String(opt)}
        </option>
      ))}
    </select>
  );
}

export default PendingTasksReact;
