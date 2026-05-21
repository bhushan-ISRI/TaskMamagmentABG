import * as React from "react";
import { useEffect, useState } from "react";
import {
  Dropdown,
  IDropdownOption,
  Icon,
  useTheme
} from "@fluentui/react";
import { useHistory } from "react-router-dom";

import actSubTypeMaster from "../../../services/bal/ActSubType";
import "../../scss/NotReleasedTable.scss"; // Reuse same glass table CSS
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";

export const ReleasedTable = (props: ITaskManagmentAbgProps) => {
  const Navigate = useHistory();
  const theme = useTheme();

  const [items, setItems] = useState<any[]>([]);
  const [filteredItems, setFilteredItems] = useState<any[]>([]);
  const [loading, setLoading] = useState<boolean>(true);

  const [filters, setFilters] = useState({
    ActionType: "",
    ActionSubType: "",
    RelatedStandard: "",
    TypeOfAction: "",
    ActionOwner: "",
  });

  const pageSize = 10;
  const [page, setPage] = useState(1);

  const paginated = React.useMemo(() => {
    const start = (page - 1) * pageSize;
    return filteredItems.slice(start, start + pageSize);
  }, [filteredItems, page]);

  /** Load Released Data */
  useEffect(() => {
    setLoading(true);
        const useid = props.context.pageContext.legacyPageContext.userId;
    actSubTypeMaster()
      .getGenericTasks(
        `ID,ParticularsAndDetails,ActionDescription,ActionOwner/Title,ActionOwner/Id,
         ActionType/ActionType,ActionSubType/ActionSubType,RelatedStandard/Standard,TypeOfAction/TypeOfAction`,
        `TypeOfAction,RelatedStandard,ActionType,ActionSubType,ActionOwner`,
        `ActionMasterStatus eq 'Released' and ActionMaster eq ${useid} `,
        { column: "Id", isAscending: false },
        5000,
        props
      )
      .then((results) => {
        const formatted = results.map((d: any) => ({
          ID: d.Id,
          ActionType: d.ActionType?.ActionType || "",
          ActionSubType: d.ActionSubType?.ActionSubType || "",
          ParticularsAndDetails: d.ParticularsAndDetails || "",
          ActionDescription: d.ActionDescription || "",
          RelatedStandard: d.RelatedStandard?.Standard || "",
          TypeOfAction: d.TypeOfAction?.TypeOfAction || "",
          ActionOwner: d.ActionOwner?.Title || "",
        }));

        setItems(formatted);
        setFilteredItems(formatted);
        setLoading(false);
      });
  }, []);

  /** Filtering */
  useEffect(() => {
    let data = [...items];

    Object.entries(filters).forEach(([key, value]) => {
      if (value) data = data.filter((i) => i[key] === value);
    });

    setFilteredItems(data);
    setPage(1);
  }, [filters, items]);

  const getOptions = (field: string): IDropdownOption[] => {
    const raw = items.map((x) => x[field]).filter((v) => v);
    const unique = Array.from(new Set(raw));
    return [{ key: "", text: "All" }, ...unique.map((u) => ({ key: u, text: u }))];
  };

  return (
    <div
      className="nr-glass-wrapper"
      style={{
        "--bg": theme.semanticColors.bodyBackground,
        "--text": theme.semanticColors.bodyText,
        "--card": theme.semanticColors.bodyStandoutBackground,
        "--border": theme.semanticColors.bodyDivider,
        "--accent": theme.palette.themePrimary,
        "--hover": theme.semanticColors.listItemBackgroundHovered
      } as React.CSSProperties}
    >
      <div className="nr-header">
        <h2>Released Actions</h2>
      </div>

      {/* Filters */}
      <div className="nr-filters glass">
        <Dropdown
          label="Action Type"
          options={getOptions("ActionType")}
          selectedKey={filters.ActionType}
          onChange={(e, o) => setFilters({ ...filters, ActionType: o?.key as string })}
        />

        <Dropdown
          label="Action Subtype"
          options={getOptions("ActionSubType")}
          selectedKey={filters.ActionSubType}
          onChange={(e, o) => setFilters({ ...filters, ActionSubType: o?.key as string })}
        />

        <Dropdown
          label="Related Standard"
          options={getOptions("RelatedStandard")}
          selectedKey={filters.RelatedStandard}
          onChange={(e, o) => setFilters({ ...filters, RelatedStandard: o?.key as string })}
        />

        <Dropdown
          label="Type Of Action"
          options={getOptions("TypeOfAction")}
          selectedKey={filters.TypeOfAction}
          onChange={(e, o) => setFilters({ ...filters, TypeOfAction: o?.key as string })}
        />

        <Dropdown
          label="Action Owner"
          options={getOptions("ActionOwner")}
          selectedKey={filters.ActionOwner}
          onChange={(e, o) => setFilters({ ...filters, ActionOwner: o?.key as string })}
        />
      </div>

      {/* Table */}
      <div className="table-glass-wrapper glass">
        {loading ? (
          <div>Loading...</div>
        ) : (
          <table className="glass-table">
            <thead>
              <tr>
                <th>Action Type</th>
                <th>Action Subtype</th>
                <th>Particulars & Details</th>
                <th>Action Description</th>
                <th>Related Standard</th>
                <th>Type Of Action</th>
                <th>Action Owner</th>
                <th>Edit</th>
                <th>View</th>
              </tr>
            </thead>

            <tbody>
              {paginated.map((row) => (
                <tr key={row.ID}>
                  <td>{row.ActionType}</td>
                  <td>{row.ActionSubType}</td>
                  <td>{row.ParticularsAndDetails}</td>
                  <td>{row.ActionDescription}</td>
                  <td>{row.RelatedStandard}</td>
                  <td>{row.TypeOfAction}</td>
                  <td>{row.ActionOwner}</td>

                  <td>
                    <Icon
                      iconName="Edit"
                      className="view-icon"
                      onClick={() =>
                        Navigate.push(`/TMEditForm/TaskID=${row.ID}/source=ActionMaster`)
                      }
                    />
                  </td>

                  <td>
                    <Icon
                      iconName="RedEye"
                      className="view-icon"
                      onClick={() =>
                        Navigate.push(`/TMViewForm/TMViewID=${row.ID}/source=ActionMaster`)
                      }
                    />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>

      {/* Pagination */}
      <div className="nr-pagination">
        <button disabled={page <= 1} onClick={() => setPage(page - 1)}>
          Previous
        </button>

        <span>
          Page {page} / {Math.ceil(filteredItems.length / pageSize)}
        </span>

        <button
          disabled={page >= Math.ceil(filteredItems.length / pageSize)}
          onClick={() => setPage(page + 1)}
        >
          Next
        </button>
      </div>
    </div>
  );
};
