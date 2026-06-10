import * as React from 'react';
import styles from './BranchesMy.module.scss';
import type { IBranchesMyProps } from './IBranchesMyProps';

interface ILocation {
  name: string;
  url: string;
}

export default class BranchesMy extends React.Component<IBranchesMyProps> {

  private locations: ILocation[] = [
    { name: "submit ideas ", url: "https://loop.cloud.microsoft" },
    { name: "Planner", url: "https://planner.cloud.microsoft/webui/myplans/recent?tid=13191850-9259-4961-a040-ae55d6dfb223" },
    { name: "Hyderabad", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/hyderabad/AllItems.aspx" },
    { name: "Bangalore", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/bangalore/AllItems.aspx" },
    { name: "Chennai", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Branchdata/AllItems.aspx" },
    { name: "Delhi", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Branchdata/AllItems.aspx" },
    { name: "Kolkata", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Branchdata/AllItems.aspx" },
    { name: "Bangalore", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Branchdata/AllItems.aspx" },
    { name: "Jaipur", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Branchdata/AllItems.aspx" },
    { name: "Visakhapatnam", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Branchdata/AllItems.aspx" },
    { name: "Ahmedabad", url: "https://sf71.sharepoint.com/sites/MYKLPOC/Lists/Branchdata/AllItems.aspx" }
  ];

  private openList = (url: string): void => {
    window.open(url, "_blank");
  };

  public render(): React.ReactElement<IBranchesMyProps> {

    return (
      <section className={styles.wrapper}>
        {this.locations.map((loc, index) => (
          <button
            key={index}
            className={styles.button}
            onClick={() => this.openList(loc.url)}
          >
            {loc.name}
          </button>
        ))}
      </section>
    );
  }
}