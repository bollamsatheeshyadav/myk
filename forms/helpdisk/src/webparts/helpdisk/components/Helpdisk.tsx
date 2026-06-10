import * as React from 'react';
import styles from './Helpdisk.module.scss';
import type { IHelpdiskProps } from './IHelpdiskProps';
import { PeoplePicker, PrincipalType } from "@pnp/spfx-controls-react/lib/PeoplePicker";

interface IHelpdiskState {
  Title: string;
  EmployeeName: string;
  Types: string;
  Message: string;
  ReportingToId: number | null;
  SolveDate: string;
}

export default class Helpdisk extends React.Component<IHelpdiskProps, IHelpdiskState> {

  constructor(props: IHelpdiskProps) {
    super(props);
    this.state = {
      Title: "",
      EmployeeName: "",
      Types: "machine",
      Message: "",
      ReportingToId: null,
      SolveDate: ""
    };
  }

  private async saveData() {
    try {
      await this.props.sp.web.lists.getByTitle("HelpDiskData1").items.add({
        Title: this.state.Title,
        EmployeeName: this.state.EmployeeName,
        Types: this.state.Types,
        Message: this.state.Message,
        ReportingToId: this.state.ReportingToId,
        SolveDate: this.state.SolveDate ? new Date(this.state.SolveDate) : null
      });

      alert("✅ Data saved successfully!");

      this.setState({
        Title: "",
        EmployeeName: "",
        Types: "machine",
        Message: "",
        ReportingToId: null,
        SolveDate: ""
      });

    } catch (err) {
      console.error("Error:", err);
      alert("❌ Error saving data. Check console.");
    }
  }

  public render(): React.ReactElement<IHelpdiskProps> {
    return (
      <section className={styles.container}>
        <h2 className={styles.header}>Help Desk Form</h2>

        <div className={styles.formGroup}>
          <label>Title</label>
          <input
            type="text"
            value={this.state.Title}
            onChange={e => this.setState({ Title: e.target.value })}
          />
        </div>

        <div className={styles.formGroup}>
          <label>Employee Name</label>
          <input
            type="text"
            value={this.state.EmployeeName}
            onChange={e => this.setState({ EmployeeName: e.target.value })}
          />
        </div>

        <div className={styles.formGroup}>
          <label>Types</label>
          <select
            value={this.state.Types}
            onChange={e => this.setState({ Types: e.target.value })}
          >
            <option value="machine">Machine</option>
            <option value="service">Service</option>
            <option value="other">Other</option>
          </select>
        </div>

        <div className={styles.formGroup}>
          <label>Message</label>
          <textarea
            value={this.state.Message}
            onChange={e => this.setState({ Message: e.target.value })}
          />
        </div>

        <div className={styles.formGroup}>
          <label>Reporting To</label>
          <PeoplePicker
            context={this.props.context as any}
            personSelectionLimit={1}
            showtooltip={true}
            required={true}
            principalTypes={[PrincipalType.User]}
            onChange={(items: string | any[]) => {
              this.setState({
                ReportingToId: items.length > 0 ? items[0].id : null
              });
            }}
          />
        </div>

        <div className={styles.formGroup}>
          <label>Solve Date</label>
          <input
            type="date"
            value={this.state.SolveDate}
            onChange={e => this.setState({ SolveDate: e.target.value })}
          />
        </div>

        <button
          className={styles.saveButton}
          onClick={() => this.saveData()}
        >
          Save
        </button>
      </section>
    );
  }
}