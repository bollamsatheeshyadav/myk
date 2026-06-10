import * as React from 'react';
import styles from './Helpdisks.module.scss';
import type { IHelpdisksProps } from './IHelpdisksProps';

import { Icon } from '@fluentui/react/lib/Icon';

import { spfi } from "@pnp/sp";
import { SPFx } from "@pnp/sp/behaviors/spfx";

import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface IState {
  Title: string;
  types: string;
  message: string;
  ReportingTo: string;
  SolveDate: string;
  EmployeeName: string;
  statusMessage: string;
}

export default class Helpdisks extends React.Component<IHelpdisksProps, IState> {

  private sp: any;

  constructor(props: IHelpdisksProps) {
    super(props);

    this.sp = spfi().using(SPFx(this.props.context));

    this.state = {
      Title: '',
      types: '',
      message: '',
      ReportingTo: '',
      SolveDate: '',
      EmployeeName: '',
      statusMessage: ''
    };
  }

  private handleSubmit = async () => {

    if (!this.state.Title || !this.state.types || !this.state.SolveDate) {
      this.setState({ statusMessage: "⚠️ Please fill required fields" });
      return;
    }

    try {
      await this.sp.web.lists.getByTitle("HelpDiskData1").items.add({
        Title: this.state.Title,
        types: this.state.types,
        message: this.state.message,
        ReportingTo: this.state.ReportingTo,
        SolveDate: new Date(this.state.SolveDate),
        EmployeeName: this.state.EmployeeName
      });

      this.setState({
        statusMessage: "✅ Data saved successfully!",
        Title: '',
        types: '',
        message: '',
        ReportingTo: '',
        SolveDate: '',
        EmployeeName: ''
      });

    } catch (error) {
      console.error(error);
      this.setState({ statusMessage: "❌ Error saving data" });
    }
  };

  public render(): React.ReactElement<IHelpdisksProps> {

    return (
      <div className={styles.wrapper}>

        <section className={styles.container}>

          <h2 className={styles.title}>HelpDesk Form</h2>

          {/* Title */}
          <div className={styles.inputGroup}>
            <Icon iconName="TextField" className={styles.icon} />
            <input
              className={styles.input}
              placeholder=" "
              value={this.state.Title}
              onChange={(e) => this.setState({ Title: e.target.value })}
            />
            <label className={styles.label}>Title</label>
          </div>

          {/* Employee */}
          <div className={styles.inputGroup}>
            <Icon iconName="Contact" className={styles.icon} />
            <input
              className={styles.input}
              placeholder=" "
              value={this.state.EmployeeName}
              onChange={(e) => this.setState({ EmployeeName: e.target.value })}
            />
            <label className={styles.label}>Employee Name</label>
          </div>

          {/* Type */}
          <div className={styles.inputGroup}>
            <Icon iconName="BulletedList" className={styles.icon} />
            <select
              className={`${styles.select} ${this.state.types ? styles.hasValue : ''}`}
              value={this.state.types}
              onChange={(e) => this.setState({ types: e.target.value })}
            >
              <option value=""></option>
              <option value="machine">Machine</option>
              <option value="service">Service</option>
              <option value="other">Other</option>
            </select>
            <label className={styles.label}>Type</label>
          </div>

          {/* Message */}
          <div className={styles.inputGroup}>
            <Icon iconName="Comment" className={styles.icon} />
            <textarea
              className={styles.input}
              placeholder=" "
              value={this.state.message}
              onChange={(e) => this.setState({ message: e.target.value })}
            />
            <label className={styles.label}>Message</label>
          </div>

          {/* Reporting */}
          <div className={styles.inputGroup}>
            <Icon iconName="ManagerSelfService" className={styles.icon} />
            <input
              className={styles.input}
              placeholder=" "
              value={this.state.ReportingTo}
              onChange={(e) => this.setState({ ReportingTo: e.target.value })}
            />
            <label className={styles.label}>Reporting To</label>
          </div>

          {/* Date */}
          <div className={styles.inputGroup}>
            <Icon iconName="Calendar" className={styles.icon} />
            <input
              type="date"
              className={styles.input}
              value={this.state.SolveDate}
              onChange={(e) => this.setState({ SolveDate: e.target.value })}
            />
            <label className={styles.label}>Solve Date</label>
          </div>

          <button className={styles.button} onClick={this.handleSubmit}>
            Submit
          </button>

          {this.state.statusMessage && (
            <p className={styles.message}>{this.state.statusMessage}</p>
          )}

        </section>
      </div>
    );
  }
}