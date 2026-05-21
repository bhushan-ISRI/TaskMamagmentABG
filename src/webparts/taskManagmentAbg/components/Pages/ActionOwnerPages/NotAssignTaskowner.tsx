import React, { useEffect, useMemo, useState } from "react";
import { useTable, useSortBy, usePagination, useFilters } from "react-table";
import * as XLSX from "xlsx";
import { loadStyles } from "@microsoft/load-themed-styles";
import { useHistory } from 'react-router-dom';
loadStyles(`
  @import url('https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css');
`);
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";

declare const _spPageContextInfo: any;

export const ActionOwnerDashboard = (props: ITaskManagmentAbgProps) => {
    const History = useHistory()
    const [data, setData] = useState<any[]>([]);
    const userId = props.context.pageContext.legacyPageContext.userId;
    const siteUrl = props.context.pageContext.web.absoluteUrl;

    // ================================
    // Fetch Data from SharePoint
    // ================================
    const loadData = async () => {
        const query =
            `${siteUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items?` +
            `$select=*,ID,ActionType/ActionType,ActionMasterComments,ParticularsAndDetails,ActionSubType/ActionSubType,` +
            `RelatedStandard/Standard,Priority,ActionDescription,TypeOfAction/TypeOfAction,ActionOwner/Title,` +
            `ActionMaster/Title&$expand=ActionType,ActionSubType,RelatedStandard,TypeOfAction,ActionOwner,ActionMaster` +
            `&$filter=ActionMasterStatus eq 'Released' and ActionOwnerStatus eq 'Not Assigned' and ActionOwner eq '${userId}'&$top=5000`;

        const res = await fetch(query, {
            headers: { Accept: "application/json;odata=verbose" },
        });

        const json = await res.json();
        setData(json.d.results);
    };

    useEffect(() => {
        loadData();
    }, []);

    // ================================
    // Excel Export
    // ================================
    const exportExcel = () => {
        const ws = XLSX.utils.json_to_sheet(data);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
        XLSX.writeFile(wb, "ActionOwnerDashboard.xlsx");
    };

    // ================================
    // Column Definition
    // ================================
    const columns: any = useMemo(
        () => [
            {
                Header: "Action Master",
                accessor: (row) => row?.ActionMaster?.Title || "",
            },
            {
                Header: "Comments",
                accessor: "ActionMasterComments",
            },
            {
                Header: "Action Type",
                accessor: (row) => row?.ActionType?.ActionType || "",
            },
            {
                Header: "Subtype",
                accessor: (row) => row?.ActionSubType?.ActionSubType || "",
            },
            {
                Header: "Details",
                accessor: "ParticularsAndDetails",
            },
            {
                Header: "Description",
                accessor: "ActionDescription",
            },
            {
                Header: "Related Standard",
                accessor: (row) => row?.RelatedStandard?.Standard || "",
            },
            {
                Header: "Type of Action",
                accessor: (row) => row?.TypeOfAction?.TypeOfAction || "",
            },
            {
                Header: "Edit",
                id: "editcolumn",
                accessor: "ID",
                disableFilters: true,
                Cell: ({ value }) => (
                    <a
                        onClick={() =>
                            History.push(`/ActionOwnerEdit/ItemId=${value}/source=ActionOwner`)
                        }
                        style={{ cursor: "pointer", marginRight: "10px" }}
                    >
                        <img
                            src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/edit-icon.png"
                            height={20}
                            width={20}
                        />
                    </a>
                ),
            },
            {
                Header: "View",
                id: "Viewcolumn",
                accessor: "ID",
                disableFilters: true,
                Cell: ({ value }) => (
                    // <button
                    //     className="btn btn-sm btn-primary"
                    //     onClick={() =>
                    //     (window.location.href =
                    //         `/sites/ABG_TrainingManagement/BJFCL/ApplicationPages/ABG/TaskManagement/CustomeForms/Forms/TMViewForm.aspx?TMViewID=${value}`)
                    //     }
                    // >
                    //     View
                    // </button>    
                    <a
                        onClick={() => History.push(`/TMViewForm/TMViewID=${value}/source=ActionOwner`)}
                    //   // href={`/sites/ABG_TrainingManagement/BJFCL/ApplicationPages/ABG/TaskManagement/CustomeForms/Forms/TMViewForm.aspx?TMViewID=${item.ID}&source=/sites/ABG_TrainingManagement/BJFCL/ApplicationPages/ABG/TaskManagement/DataTable/ActionMasterLP.aspx`}
                    //   target="_blank"
                    >
                        <img
                            src="/sites/ABG_TrainingManagement/BJFCL/SiteAssets/Icons/View-icon1.png"
                            height={20}
                            width={20}
                        />
                    </a>
                ),
            },
        ],
        []
    );

    // ================================
    // Table Setup
    // ================================
    const defaultColumn = useMemo(
        () => ({
            Filter: SelectFilter,
        }),
        []
    );

    function SelectFilter({ column: { filterValue, setFilter, preFilteredRows, id } }) {
        const options = new Set();
        preFilteredRows.forEach((row) => {
            options.add(row.values[id]);
        });

        return (
            <select
                className="form-control"
                value={filterValue || ""}
                onChange={(e) => setFilter(e.target.value || undefined)}
            >
                <option value="">All</option>

                {Array.from(options).map((opt: any, i) => (
                    <option key={i} value={opt}>
                        {opt}
                    </option>
                ))}
            </select>

        );
    }

    // Main React-Table Hook
    const {
        getTableProps,
        getTableBodyProps,
        headerGroups,
        prepareRow,
        page,
        setPageSize,
        nextPage,
        previousPage,
        canNextPage,
        canPreviousPage,
        state: { pageIndex },
    }: any = useTable(
        {
            columns,
            data,
            defaultColumn,
            initialState: { pageSize: 25 },
        },
        useFilters,
        useSortBy,
        usePagination
    );

    return (
        <div className="container-fluid">

            {/* Export Button */}
            <div className="text-end p-2">
                <button className="btn btn-danger" onClick={exportExcel}>
                    <i className="fa fa-file"></i> Export to Excel
                </button>
            </div>

            {/* Table */}
            <div className="table-glass-wrapper ">
                <table
                    {...getTableProps()} className="glass-table2 table table-bordered table-hover">
                    <thead>
                        {headerGroups.map((hg) => (
                            <>
                                <tr {...hg.getHeaderGroupProps()}>
                                    {hg.headers.map((col) => (
                                        <th {...col.getHeaderProps(col.getSortByToggleProps())}>
                                            {col.render("Header")}
                                            <span>
                                                {col.isSorted ? (col.isSortedDesc ? " 🔽" : " 🔼") : ""}
                                            </span>
                                        </th>
                                    ))}
                                </tr>

                                {/* Filter Row */}
                                <tr>
                                    {hg.headers.map((col) => (
                                        <th>{col.canFilter ? col.render("Filter") : ""}</th>
                                    ))}
                                </tr>
                            </>
                        ))}
                    </thead>

                    <tbody {...getTableBodyProps()}>
                        {page.map((row) => {
                            prepareRow(row);
                            return (
                                <tr {...row.getRowProps()}>
                                    {row.cells.map((cell) => (
                                        <td {...cell.getCellProps()}>{cell.render("Cell")}</td>
                                    ))}
                                </tr>
                            );
                        })}
                    </tbody>
                </table>
            </div>

            {/* Pagination */}
            <div className="d-flex justify-content-between p-2">
                <button className="btn btn-secondary" disabled={!canPreviousPage} onClick={previousPage}>
                    Previous
                </button>

                <button className="btn btn-secondary" disabled={!canNextPage} onClick={nextPage}>
                    Next
                </button>
            </div>
        </div>
    );
};
