import * as React from "react";
import { useEffect, useState } from "react";
import { useHistory } from "react-router-dom";
import {
  Dropdown,
  IDropdownOption,
  PrimaryButton,
  Icon,
  useTheme
} from "@fluentui/react";

import actSubTypeMaster from "../../../services/bal/ActSubType";
import "../../scss/NotReleasedTable.scss";
import { ITaskManagmentAbgProps } from "../../ITaskManagmentAbgProps";

export const NotReleasedTable = (props: ITaskManagmentAbgProps) => {
  const History = useHistory();
  const theme = useTheme();

  const [items, setItems] = useState<any[]>([]);
  const [filteredItems, setFilteredItems] = useState<any[]>([]);
  const [loading, setLoading] = useState<boolean>(true);
  const [selected, setSelected] = useState<Set<number>>(new Set());

  const [filters, setFilters] = useState({
    ActionType: "",
    ActionSubType: "",
    RelatedStandard: "",
    TypeOfAction: "",
    ActionOwner: ""
  });

  const pageSize = 10;
  const [page, setPage] = useState(1);

  const paginated = React.useMemo(() => {
    const start = (page - 1) * pageSize;
    return filteredItems.slice(start, start + pageSize);
  }, [filteredItems, page]);


  /** Load data */
  useEffect(() => {
    LoadItems()
  }, []);

  const LoadItems = () =>{

setLoading(true);
    const useid = props.context.pageContext.legacyPageContext.userId;
    actSubTypeMaster()
      .getGenericActions(
        `ID,ParticularsAndDetails,ActionDescription,ActionOwner/Title,ActionOwner/Id,
         ActionType/ActionType,ActionSubType/ActionSubType,RelatedStandard/Standard,TypeOfAction/TypeOfAction`,
        `TypeOfAction,RelatedStandard,ActionType,ActionSubType,ActionOwner`,
        `ActionMasterStatus eq 'Not Released' and ActionMaster eq ${useid} `,
        { column: "Id", isAscending: false },
        5000,
        props
      )
      .then((results) => {
        const formatted = results.map((r: any) => ({
          ID: r.Id,
          ActionType: r.ActionType?.ActionType || "",
          ActionSubType: r.ActionSubType?.ActionSubType || "",
          ParticularsAndDetails: r.ParticularsAndDetails || "",
          ActionDescription: r.ActionDescription || "",
          RelatedStandard: r.RelatedStandard?.Standard || "",
          TypeOfAction: r.TypeOfAction?.TypeOfAction || "",
          ActionOwner: r.ActionOwner?.Title || ""
        }));

        setItems(formatted);
        setFilteredItems(formatted);
        setLoading(false);
      });
  }

  /** Filter logic */
  useEffect(() => {
    let data = [...items];
    Object.entries(filters).forEach(([k, v]) => {
      if (v) data = data.filter((i) => i[k] === v);
    });
    setFilteredItems(data);
    setPage(1);
  }, [filters, items]);

  const getOptions = (field: string): IDropdownOption[] => {
    const raw = items.map((i: any) => i[field]).filter((x) => x);
    const unique = Array.from(new Set(raw));
    return [{ key: "", text: "All" }, ...unique.map((u) => ({ key: u, text: u }))];
  };

  /** Handle row select */
  const toggleSelect = (id: number) => {
    const newSet = new Set(selected);
    newSet.has(id) ? newSet.delete(id) : newSet.add(id);
    setSelected(newSet);
  };

  /** Release selected rows */
  const releaseSelected = async () => {
  if (!selected.size) return alert("Please select at least one row.");

  for (const id of Array.from(selected)) {
    await actSubTypeMaster().updateGenericAction(id, "Released", props);
  }

  alert("Released successfully.");
  setSelected(new Set());
  await LoadItems();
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
      {/* Header */}
      <div className="nr-header">
        <h2>Not Released Actions</h2>

        <PrimaryButton
          text="Release Selected"
          disabled={selected.size === 0}
          onClick={releaseSelected}
        />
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
          onChange={(e, o) =>
            setFilters({ ...filters, RelatedStandard: o?.key as string })
          }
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

      {/* Table Panel */}
      <div className="table-glass-wrapper glass">
        {loading ? (
          <div className="loading">Loading...</div>
        ) : (
          <table className="glass-table">
            <thead>
              <tr>
                <th>Select</th>
                <th>Action Type</th>
                <th>Action Subtype</th>
                <th>Particulars & Details</th>
                <th>Action Description</th>
                <th>Related Standard</th>
                <th>Type Of Action</th>
                <th>Action Owner</th>
                <th>View</th>
              </tr>
            </thead>

            <tbody>
              {paginated.map((row) => (
                <tr key={row.ID} className={selected.has(row.ID) ? "selected" : ""}>
                  <td>
                    <input
                      type="checkbox"
                      checked={selected.has(row.ID)}
                      onChange={() => toggleSelect(row.ID)}
                    />
                  </td>

                  <td>{row.ActionType}</td>
                  <td>{row.ActionSubType}</td>
                  <td>{row.ParticularsAndDetails}</td>
                  <td>{row.ActionDescription}</td>
                  <td>{row.RelatedStandard}</td>
                  <td>{row.TypeOfAction}</td>
                  <td>{row.ActionOwner}</td>

                  <td>
                    <Icon
                      iconName="RedEye"
                      className="view-icon"
                      onClick={() =>
                        History.push(
                          `/TMActionViewForm/TaskActionID=${row.ID}/source=ActionMaster`
                        )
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
