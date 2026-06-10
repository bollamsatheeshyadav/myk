import * as React from 'react';
import styles from './Quickslinks.module.scss';
import type { IQuickslinksProps } from './IQuickslinksProps';


export default class Quicklinks extends React.Component<IQuickslinksProps> {

  private quickLinks = [
    { title: "HR Data", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/HR%20Data/AllItems.aspx" },
    { title: "Finance Data", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Finance%20Data/AllItems.aspx" },
    { title: "Employee List", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Employee%20List/AllItems.aspx" },

    { title: "Airport Data", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Airport%20Data/AllItems.aspx?npsAction=createList" },
    { title: "Operations", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Operations/AllItems.aspx" },
    { title: "Training Data", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Airport%20Data/AllItems.aspx" },

    { title: "Reports", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Airport%20Data/AllItems.aspx" },
    { title: "Attendance", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Incidents/AllItems.aspx" },

    { title: "Branch data", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Incidents/AllItems.aspx" },
    { title: "locations", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Incidents/AllItems.aspx" }
    
    
  ];

  public render(): React.ReactElement<IQuickslinksProps> {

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
