import React, { useEffect, useMemo, useState } from "react";
import { useTable, useSortBy, useFilters, usePagination } from "react-table";
import * as XLSX from "xlsx";
import { loadStyles } from "@microsoft/load-themed-styles";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";
import { useHistory } from 'react-router-dom'
declare const _spPageContextInfo: any;

// Load Bootstrap for styling
loadStyles(`
  @import url('https://cdn.jsdelivr.net/npm/bootstrap@5.3.2/dist/css/bootstrap.min.css');
`);

export const NotApplicableTaskOwner = (props: ITaskManagmentAbgProps) => {
  const History = useHistory();
  const [data, setData] = useState<any[]>([]);

  const userId = props.context.pageContext.legacyPageContext?.userId

  const siteUrl = props.context.pageContext.web.absoluteUrl;

  // -----------------------------
  // Load Data From SharePoint
  // -----------------------------
  const loadData = async () => {
    const query =
      `${siteUrl}/_api/web/lists/GetByTitle('GenericTasks')/Items?` +
      `$select=*,ID,ActionType/ActionType,ActionMasterComments,ParticularsAndDetails,` +
      `ActionSubType/ActionSubType,RelatedStandard/Standard,ActionDescription,` +
      `TypeOfAction/TypeOfAction,ActionMaster/Title,ActionOwner/Title` +
      `&$expand=ActionType,ActionSubType,RelatedStandard,TypeOfAction,ActionMaster,ActionOwner` +
      `&$filter=ActionMasterStatus eq 'Released' and ActionOwnerStatus eq 'Not Applicable' and ActionOwner eq '${userId}'` +
      `&$top=5000`;

    const response = await fetch(query, {
      method: "GET",
      headers: {
        Accept: "application/json;odata=verbose",
      },
    });

    const json = await response.json();
    setData(json.d.results);
  };

  useEffect(() => {
    loadData();
  }, []);

  // -----------------------------
  // Excel Export
  // -----------------------------
  const exportExcel = () => {
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "NA_Tasks");
    XLSX.writeFile(wb, "NotApplicableTasks.xlsx");
  };

  // -----------------------------
  // Columns
  // -----------------------------
  const columns: any = useMemo(
    () => [
      {
        Header: "Action Master",
        accessor: (row) => row.ActionMaster?.Title || "",
      },
      {
        Header: "Action Master Comments",
        accessor: "ActionMasterComments",
      },
      {
        Header: "Action Type",
        accessor: (row) => row.ActionType?.ActionType || "",
      },
      {
        Header: "Action Subtype",
        accessor: (row) => row.ActionSubType?.ActionSubType || "",
      },
      {
        Header: "Particulars and Details",
        accessor: "ParticularsAndDetails",
      },
      {
        Header: "Action Description",
        accessor: "ActionDescription",
      },
      {
        Header: "Related Standard",
        accessor: (row) => row.RelatedStandard?.Standard || "",
      },
      {
        Header: "Type of Action",
        accessor: (row) => row.TypeOfAction?.TypeOfAction || "",
      },
      {
        Header: "View",
        accessor: "ID",
        disableFilters: true,
        Cell: ({ value }) => (

          <a
            onClick={() => History.push(`/TMViewForm/TMViewID=${value}/source=ActionOwner`)}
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

  // -----------------------------
  // Filter Component
  // -----------------------------
  const defaultColumn = useMemo(
    () => ({
      Filter: SelectFilter,
    }),
    []
  );

  function SelectFilter({
    column: { filterValue, setFilter, preFilteredRows, id },
  }) {
    const optionSet = new Set<any>();
    preFilteredRows.forEach((row) => {
      optionSet.add(row.values[id]);
    });

    const options = Array.from(optionSet);

    return (
      <select
        className="form-control"
        value={filterValue || ""}
        onChange={(e) => setFilter(e.target.value || undefined)}
      >
        <option value="">All</option>
        {options.map((opt, i) => (
          <option key={i} value={opt}>
            {opt}
          </option>
        ))}
      </select>
    );
  }

  // -----------------------------
  // React Table Hook
  // -----------------------------
  const {
    getTableProps,
    getTableBodyProps,
    headerGroups,
    page,
    prepareRow,
    nextPage,
    previousPage,
    canNextPage,
    canPreviousPage,
  } = useTable(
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
    <div className="container-fluid mt-3">

      {/* Export button */}
      <div className="text-end p-2">
        <button className="btn btn-danger" onClick={exportExcel}>
          <i className="fa fa-file"></i> Export to Excel
        </button>
      </div>

      {/* Data Table */}
      <div className="table-glass-wrapper ">
        <table
          {...getTableProps()}
          className="glass-table2 table table-bordered table-hover"
        >
          <thead>
            {headerGroups.map((headerGroup) => (
              <>
                <tr {...headerGroup.getHeaderGroupProps()}>
                  {headerGroup.headers.map((column) => (
                    <th {...column.getHeaderProps(column.getSortByToggleProps())}>
                      {column.render("Header")}
                      <span>
                        {column.isSorted
                          ? column.isSortedDesc
                            ? " 🔽"
                            : " 🔼"
                          : ""}
                      </span>
                    </th>
                  ))}
                </tr>

                {/* Filter Row */}
                <tr>
                  {headerGroup.headers.map((column) => (
                    <th>{column.canFilter ? column.render("Filter") : ""}</th>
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
        <button
          className="btn btn-secondary"
          disabled={!canPreviousPage}
          onClick={previousPage}
        >
          Previous
        </button>
        <button
          className="btn btn-secondary"
          disabled={!canNextPage}
          onClick={nextPage}
        >
          Next
        </button>
      </div>
    </div>
  );
};
