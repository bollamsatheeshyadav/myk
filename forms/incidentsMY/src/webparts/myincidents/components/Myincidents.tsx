import * as React from 'react';
import styles from './Myincidents.module.scss';
import type { IMyincidentsProps } from './IMyincidentsProps';

import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface IState {
  ProductNamess: string;
  type: string;
  Budget: number;
  duration: string;
  projectHead: string;
}

export default class Myincidents extends React.Component<IMyincidentsProps, IState> {

  private sp = spfi().using(SPFx(this.props.context));

  constructor(props: IMyincidentsProps) {
    super(props);

    this.state = {
      ProductNamess: "",
      type: "",
      Budget: 0,
      duration: "",
      projectHead: ""
    };
  }

  private handleChange = (e: any) => {

    const { name, value } = e.target;

    if (name === "Budget") {
      this.setState({ Budget: Number(value) });
    } else {
      this.setState({ [name]: value } as any);
    }

  }

private saveData = async () => {

  try {

    await this.sp.web.lists.getByTitle("MYKL-DATA").items.add({

      Title: this.state.ProductNamess,
      ProductNamess: this.state.ProductNamess,
      type: this.state.type,
      Budget: this.state.Budget,
      duration : new Date(this.state.duration ),
      projectHead: this.state.projectHead

    });
    alert("Data Saved Successfully");

    this.setState({
      ProductNamess: "",
      type: "",
      Budget: 0,
      duration: "",
      projectHead: ""
    });

  }
  catch (error) {
    console.log(error);
  }

}
  public render(): React.ReactElement<IMyincidentsProps> {

    return (

      <section className={styles.container}>

        <h2 className={styles.heading}>MYKL Project Entry</h2>

        {/* Product Name */}
        <label className={styles.label}>Product Name</label>
        <input
          className={styles.input}
          name="ProductNames"
          placeholder="Enter Product Name"
          value={this.state.ProductNamess}
          onChange={this.handleChange}
        />

        {/* Type */}
        <label className={styles.label}>Type</label>
        <select
          className={styles.input}
          name="Type"
          value={this.state.type}
          onChange={this.handleChange}
        >

          <option value="">Select Type</option>
          <option>Cleaning Solutions</option>
          <option>Cement Additive</option>
          <option>Sound Control</option>
          <option>Stone Adhesive</option>
          <option>Application Tools</option>

        </select>

        {/* Budget */}
        <label className={styles.label}>Budget</label>
        <input
          className={styles.input}
          type="number"
          name="Budget"
          placeholder="Enter Budget Amount"
          value={this.state.Budget}
          onChange={this.handleChange}
        />

        {/* Duration */}
        <label className={styles.label}>Duration</label>
        <input
          className={styles.input}
          type="date"
          name="Duration"
          value={this.state.duration}
          onChange={this.handleChange}
        />

        {/* Project Head */}
        <label className={styles.label}>Project Head</label>
        <input
          className={styles.input}
          name="ProjectHead"
          placeholder="Enter Project Head Name"
          value={this.state.projectHead}
          onChange={this.handleChange}
        />

        <button
          className={styles.button}
          onClick={this.saveData}
        >
          Save
        </button>

      </section>

    );
  }
}