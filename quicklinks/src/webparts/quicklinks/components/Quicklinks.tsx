import * as React from 'react';
import styles from './Quicklinks.module.scss';
import type { IQuicklinksProps } from './IQuicklinksProps';

export default class Quicklinks extends React.Component<IQuicklinksProps> {

  private quickLinks = [
    { title: "HR Data", url: "https://yoursharepoint/Shared%20Documents/hr.xlsx" },
    { title: "Finance Data", url: "https://yoursharepoint/Shared%20Documents/finance.xlsx" },
    { title: "Employee List", url: "https://yoursharepoint/Shared%20Documents/employees.xlsx" },

    { title: "Airport Data", url: "https://yoursharepoint/Shared%20Documents/airport.xlsx" },
    { title: "Operations", url: "https://yoursharepoint/Shared%20Documents/operations.xlsx" },
    { title: "Training Data", url: "https://yoursharepoint/Shared%20Documents/training.xlsx" },

    { title: "Reports", url: "https://yoursharepoint/Shared%20Documents/reports.xlsx" },
    { title: "Attendance", url: "https://yoursharepoint/Shared%20Documents/attendance.xlsx" }
    
  ];

  public render(): React.ReactElement<IQuicklinksProps> {

    return (
      <section className={styles.quickLinksContainer}>

        {this.quickLinks.map((item, index) => (
          <div
            key={index}
            className={styles.quickButton}
            onClick={() => window.open(item.url, "_blank")}
          >
            {item.title}
          </div>
        ))}

      </section>
    );
  }
}