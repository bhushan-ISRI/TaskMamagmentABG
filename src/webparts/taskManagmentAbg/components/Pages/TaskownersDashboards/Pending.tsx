import React, { useEffect, useState } from "react";
import DataTable from "react-data-table-component";
import * as XLSX from "xlsx";
import "../../scss/PendingTasks.scss";
import { useHistory } from "react-router-dom";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";

export default function PendingTaskTable(props: ITaskManagmentAbgProps) {
  const webUrl = props.context.pageContext.web.absoluteUrl;
  const userId = props.context.pageContext.legacyPageContext.userId;
  const history = useHistory();

  const [rows, setRows] = useState<any[]>([]);
  const [filteredRows, setFilteredRows] = useState<any[]>([]);
  const [filters, setFilters] = useState<any>({});
  const [loading, setLoading] = useState(true);

  // ---------------------------
  // Load SharePoint All Data (Handles Pagination __next)
  // ---------------------------
  const loadAll = async (url: string, acc: any[] = []): Promise<any[]> => {
    const resp = await fetch(url, { headers: { accept: "application/json;odata=verbose" } });
    const json = await resp.json();
    const merged = [...acc, ...json.d.results];
    return json.d.__next ? loadAll(json.d.__next, merged) : merged;
  };

  useEffect(() => {
    const url =
      `${webUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items?` +
      `$select=*,ID,ActionType/ActionType,ActionSubType/ActionSubType,RelatedStandard/Standard,TypeOfAction/TypeOfAction,ActionOwner/Title,TaskOwner/Id` +
      `&$expand=ActionType,ActionSubType,RelatedStandard,TypeOfAction,ActionOwner,TaskOwner` +
      `&$filter=ActionOwnerStatus eq 'Assigned' and TaskOwnerStatus eq 'Pending' and TaskOwner eq ${userId}&$top=5000`;

    loadAll(url).then((raw) => {
      const data = raw.map((x: any) => ({
        ActionType: x.ActionType?.ActionType ?? "",
        ActionSubType: x.ActionSubType?.ActionSubType ?? "",
        Details: x.ParticularsAndDetails ?? "",
        Description: x.ActionDescription ?? "",
        RelatedStandard: x.RelatedStandard?.Standard ?? "",
        TypeOfAction: x.TypeOfAction?.TypeOfAction ?? "",
        ActionOwner: x.ActionOwner?.Title ?? "",
        ActionOwnerComments: x.ActionOwnerComments ?? "",
        Priority: x.Priority ?? "",
        TaskDescription: x.TaskDescription ?? "",
        TargetDate: formatDate(x.TargetDate),
        RevisedTargetDate: formatDate(x.RevisedTargetDate),
        ID: x.ID,
      }));

      setRows(data);
      setFilteredRows(data);
      setLoading(false);
    });
  }, []);

  const formatDate = (d: string) => {
    if (!d) return "";
    const dt = new Date(d);
    return `${dt.getDate()}/${dt.getMonth() + 1}/${dt.getFullYear()}`;
  };

  // ---------------------------
  // Dropdown Filtering
  // ---------------------------
  const handleFilter = (field: string, val: string) => {
    setFilters({ ...filters, [field]: val });
  };

  useEffect(() => {
    let temp = [...rows];
    Object.keys(filters).forEach((f) => {
      if (filters[f] && filters[f] !== "All") {
        temp = temp.filter((r) => String(r[f]) === String(filters[f]));
      }
    });
    setFilteredRows(temp);
  }, [filters, rows]);

  const getDropdownOptions = (col: string) => {
    const arr = rows.map((r) => r[col]).filter(Boolean);
    return ["All", ...Array.from(new Set(arr))];
  };

  // ---------------------------
  // Export to Excel
  // ---------------------------
  const exportExcel = () => {
    const sheet = XLSX.utils.json_to_sheet(filteredRows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, "Pending Tasks");
    XLSX.writeFile(workbook, "PendingTasks.xlsx");
  };

  // ---------------------------
  // Actions
  // ---------------------------
  const handleEdit = (id: number) => {
    history.push(`/TaskEditForm/ItemId=${id}/source=TaskOwner`);
  };

  const handleView = (id: number) => {
    history.push(`/TMViewForm/TMViewID=${id}/source=TaskOwner`);
  };

  // ---------------------------
  // Table Columns
  // ---------------------------
  // const columns: any = [
  //   {
  //     name: (
  //       <div className="filter-header">
  //         <label>Action Type</label>
  //         <select onChange={(e) => handleFilter("ActionType", e.target.value)}>
  //           {getDropdownOptions("ActionType").map((v) => (
  //             <option value={v}>{v}</option>
  //           ))}
  //         </select>
  //       </div>
  //     ),
  //     selector: (r) => r.ActionType,
  //     sortable: true,
  //   },
  //   {
  //     name: (
  //       <div className="filter-header">
  //         Action Subtype
  //         <select onChange={(e) => handleFilter("ActionSubType", e.target.value)}>
  //           {getDropdownOptions("ActionSubType").map((v) => (
  //             <option value={v}>{v}</option>
  //           ))}
  //         </select>
  //       </div>
  //     ),
  //     selector: (r) => r.ActionSubType,
  //     sortable: true,
  //   },
  //   {
  //     name: (
  //       <div className="filter-header">
  //         Particulars & Details
  //         <select onChange={(e) => handleFilter("Details", e.target.value)}>
  //           {getDropdownOptions("Details").map((v) => (
  //             <option value={v}>{v}</option>
  //           ))}
  //         </select>
  //       </div>
  //     ),
  //     selector: (r) => r.Details,
  //     sortable: true,
  //     grow: 2,
  //   },
  //   {
  //     name: (
  //       <div className="filter-header">
  //         Action Description
  //         <select onChange={(e) => handleFilter("Description", e.target.value)}>
  //           {getDropdownOptions("Description").map((v) => (
  //             <option value={v}>{v}</option>
  //           ))}
  //         </select>
  //       </div>
  //     ),
  //     selector: (r) => r.Description,
  //     sortable: true,
  //     grow: 2,
  //   },
  //   {
  //     name: (
  //       <div className="filter-header">
  //         Related Standard
  //         <select onChange={(e) => handleFilter("RelatedStandard", e.target.value)}>
  //           {getDropdownOptions("RelatedStandard").map((v) => (
  //             <option value={v}>{v}</option>
  //           ))}
  //         </select>
  //       </div>
  //     ),
  //     selector: (r) => r.RelatedStandard,
  //     sortable: true,
  //   },
  //   {
  //     name: (
  //       <div className="filter-header">
  //         Type Of Action
  //         <select onChange={(e) => handleFilter("TypeOfAction", e.target.value)}>
  //           {getDropdownOptions("TypeOfAction").map((v) => (
  //             <option value={v}>{v}</option>
  //           ))}
  //         </select>
  //       </div>
  //     ),
  //     selector: (r) => r.TypeOfAction,
  //     sortable: true,
  //   },
  //   {
  //     name: (
  //       <div className="filter-header">
  //         Action Owner
  //         <select onChange={(e) => handleFilter("ActionOwner", e.target.value)}>
  //           {getDropdownOptions("ActionOwner").map((v) => (
  //             <option value={v}>{v}</option>
  //           ))}
  //         </select>
  //       </div>
  //     ),
  //     selector: (r) => r.ActionOwner,
  //     sortable: true,
  //   },

  //   {
  //     name: "Priority",
  //     selector: (r) => r.Priority,
  //     sortable: true,
  //   },
  //   {
  //     name: "Task Description",
  //     selector: (r) => r.TaskDescription,
  //     sortable: true,
  //   },
  //   {
  //     name: "Target Date",
  //     selector: (r) => r.TargetDate,
  //     sortable: true,
  //   },

  //   {
  //     name: "Edit",
  //     cell: (r) => (
  //       <img
  //         src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/Edit-icon.png"
  //         height="20"
  //         width="20"
  //         style={{ cursor: "pointer" }}
  //         onClick={() => handleEdit(r.ID)}
  //       />
  //     ),
  //     width: "70px",
  //   },

  //   {
  //     name: "View",
  //     cell: (r) => (
  //       <img
  //         src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/View-icon1.png"
  //         height="20"
  //         width="20"
  //         style={{ cursor: "pointer" }}
  //         onClick={() => handleView(r.ID)}
  //       />
  //     ),
  //     width: "70px",
  //   },
  // ];

  // return (
  //   <div className="pending-container">
  //     <button className="export-btn btn-danger" onClick={exportExcel}>Export to Excel</button>

  //     <DataTable
  //       columns={columns}
  //       data={filteredRows}
  //       progressPending={loading}
  //       pagination
  //       dense
  //       highlightOnHover
  //       fixedHeader
  //     />
  //   </div>
  // );

  return (
    <div className="pending-container">

      <button className="export-btn btn-danger" onClick={exportExcel}>

        Export to Excel
      </button>

      <div className="table-glass-wrapper table-wrapper">
        <table className="pending-table">
          <thead>
            <tr>
              <th>Action Type</th>
              <th>Action Subtype</th>
              <th>Particulars & Details</th>
              <th>Action Description</th>
              <th>Related Standard</th>
              <th>Type Of Action</th>
              <th>Action Owner</th>
              <th>Priority</th>
              <th>Task Description</th>
              <th>Target Date</th>
              <th>Edit</th>
              <th>View</th>
            </tr>
            <tr>
              <th>
                <select onChange={(e) => handleFilter("ActionType", e.target.value)}>

                  {getDropdownOptions("ActionType").map((v) => (
                    <option value={v}>{v}</option>

                  ))}
                </select>
              </th>
              <th>
                <select onChange={(e) => handleFilter("ActionSubType", e.target.value)}>

                  {getDropdownOptions("ActionSubType").map((v) => (
                    <option value={v}>{v}</option>

                  ))}
                </select>
              </th>
              <th>
                <select onChange={(e) => handleFilter("Details", e.target.value)}>

                  {getDropdownOptions("Details").map((v) => (
                    <option value={v}>{v}</option>

                  ))}
                </select>
              </th>
              <th>
                <select onChange={(e) => handleFilter("Description", e.target.value)}>

                  {getDropdownOptions("Description").map((v) => (
                    <option value={v}>{v}</option>

                  ))}
                </select>
              </th>
              <th>
                <select onChange={(e) => handleFilter("RelatedStandard", e.target.value)}>

                  {getDropdownOptions("RelatedStandard").map((v) => (
                    <option value={v}>{v}</option>

                  ))}
                </select>
              </th>
              <th>
                <select onChange={(e) => handleFilter("TypeOfAction", e.target.value)}>

                  {getDropdownOptions("TypeOfAction").map((v) => (
                    <option value={v}>{v}</option>

                  ))}
                </select>
              </th>
              <th>
                <select onChange={(e) => handleFilter("ActionOwner", e.target.value)}>

                  {getDropdownOptions("ActionOwner").map((v) => (
                    <option value={v}>{v}</option>

                  ))}
                </select>
              </th>
              <th></th>
              <th></th>
              <th></th>
              <th></th>
              <th></th>
            </tr>
          </thead>
          <thead>
            <tr>
              {/* <th>
                <div className="filter-header">
                  <label>Action Type</label>
                  <select onChange={(e) => handleFilter("ActionType", e.target.value)}>

                    {getDropdownOptions("ActionType").map((v) => (
                      <option value={v}>{v}</option>

                    ))}
                  </select>
                </div>
              </th> */}

              {/* <th>
                <div className="filter-header">
                  <label>Action Subtype</label>
                  <select onChange={(e) => handleFilter("ActionSubType", e.target.value)}>

                    {getDropdownOptions("ActionSubType").map((v) => (
                      <option value={v}>{v}</option>

                    ))}
                  </select>
                </div>
              </th> */}

              {/* <th>
                <div className="filter-header">
                  <label>Particulars & Details</label>
                  <select onChange={(e) => handleFilter("Details", e.target.value)}>

                    {getDropdownOptions("Details").map((v) => (
                      <option value={v}>{v}</option>

                    ))}
                  </select>
                </div>
              </th> */}

              {/* <th>
                <div className="filter-header">
                  <label>Action Description</label>
                  <select onChange={(e) => handleFilter("Description", e.target.value)}>

                    {getDropdownOptions("Description").map((v) => (
                      <option value={v}>{v}</option>

                    ))}
                  </select>
                </div>
              </th> */}

              {/* <th>
                <div className="filter-header">
                  <label>Related Standard</label>
                  <select onChange={(e) => handleFilter("RelatedStandard", e.target.value)}>

                    {getDropdownOptions("RelatedStandard").map((v) => (
                      <option value={v}>{v}</option>

                    ))}
                  </select>
                </div>
              </th> */}

              {/* <th>
                <div className="filter-header">
                  <label>Type Of Action</label>
                  <select onChange={(e) => handleFilter("TypeOfAction", e.target.value)}>

                    {getDropdownOptions("TypeOfAction").map((v) => (
                      <option value={v}>{v}</option>

                    ))}
                  </select>
                </div>
              </th> */}

              {/* <th>
                <div className="filter-header">
                  <label>Action Owner</label>
                  <select onChange={(e) => handleFilter("ActionOwner", e.target.value)}>

                    {getDropdownOptions("ActionOwner").map((v) => (
                      <option value={v}>{v}</option>

                    ))}
                  </select>
                </div>
              </th> */}

              {/* <th>Priority</th>
              <th>Task Description</th>
              <th>Target Date</th>
              <th>Edit</th>
              <th>View</th> */}
            </tr>
          </thead>

          <tbody>

            {loading ? (
              <tr><td colSpan={12} className="loading">Loading...</td></tr>

            ) : filteredRows.length === 0 ? (
              <tr><td colSpan={12} className="loading">No Records Found</td></tr>

            ) : (

              filteredRows.map((r) => (
                <tr key={r.ID}>
                  <td>{r.ActionType}</td>
                  <td>{r.ActionSubType}</td>
                  <td>{r.Details}</td>
                  <td>{r.Description}</td>
                  <td>{r.RelatedStandard}</td>
                  <td>{r.TypeOfAction}</td>
                  <td>{r.ActionOwner}</td>
                  <td>{r.Priority}</td>
                  <td>{r.TaskDescription}</td>
                  <td>{r.TargetDate}</td>

                  <td>
                    <img

                      src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/Edit-icon.png"

                      height="20"

                      width="20"

                      style={{ cursor: "pointer" }}

                      onClick={() => handleEdit(r.ID)}

                    />
                  </td>

                  <td>
                    <img

                      src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/View-icon1.png"

                      height="20"

                      width="20"

                      style={{ cursor: "pointer" }}

                      onClick={() => handleView(r.ID)}

                    />
                  </td>
                </tr>

              ))

            )}
          </tbody>
        </table>
      </div>
    </div>

  );


}
