import React, { useState } from "react";
import "../scss/LandingPage.scss";
import { useHistory } from "react-router-dom";
import { ITaskManagmentAbgProps } from "../ITaskManagmentAbgProps";

interface DropdownItem {
  label: string;
  link: string;
}

interface CardItem {
  label: string;
  icon: string;
  link?: string;
  dropdown?: DropdownItem[];
}

export default function Dashboard(props: ITaskManagmentAbgProps) {

  const History = useHistory();
  const [openIndex, setOpenIndex] = useState<number | null>(null);

  const handleCardClick = (index: number, card: CardItem) => {
    if (card.dropdown) {
      // toggle the dropdown
      setOpenIndex(openIndex === index ? null : index);
    } else if (card.link) {
      History.push(card.link);
    }
  };

  const cards: CardItem[] = [
    { label: "Action Master", icon: "📝", link: "/ActionMaster" },
    { label: "Action Owner", icon: "👤", link: "/ActionOwner" },
    { label: "Task Owner", icon: "📌", link: "/TaskOwner" },
    {
      label: "Master Data",
      icon: "📚",
      dropdown: [
        { label: "Action Type Master", link: "/action-type-master" },
        { label: "Action Sub Type Master", link: "/action-subtype-master" },
        { label: "Task Standard Master", link: "/task-standard-master" },
        { label: "Type Of ActionMaster", link: "/typeof-actionmaster" },
      ],
    },
    { label: "Comprehensive Report", icon: "📊", link: "/comprehensive-report" },
    { label: "Action Status Report", icon: "📈", link: "/action-status-report" },
    { label: "Task Owner Report", icon: "📘", link: "/task-owner-report" },
    { label: "Action Type Wise Status", icon: "📅", link: "/action-type-wise-status" },
  ];

  return (
    <div className="dashboard-simple">

      <div className="navbar-simple">
        <div className="logo">Task Management</div>
      </div>

      <h1 className="title-simple">Dashboard</h1>

      <div className="cards-simple">

        {cards.map((c, i) => (
          <div key={i} className="card-simple">

            {/* CARD CLICK HANDLER */}
            <div onClick={() => handleCardClick(i, c)}>
              <div className="icon-simple">{c.icon}</div>
              <div className="label-simple">{c.label}</div>
            </div>

            {/* SHOW DROPDOWN ONLY IF ACTIVE */}
            {c.dropdown && openIndex === i && (
              <div className="dropdown-simple">
                {c.dropdown.map((d, j) => (
                  <div
                    key={j}
                    className="dropdown-item-simple"
                    onClick={() => (window.location.href = d.link)}
                  >
                    {d.label}
                  </div>
                ))}
              </div>
            )}

          </div>
        ))}

      </div>
    </div>
  );
}
