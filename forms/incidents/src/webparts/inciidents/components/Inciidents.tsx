// import * as React from 'react';
// import styles from './Inciidents.module.scss';
// import type { IInciidentsProps } from './IInciidentsProps';

// import { spfi, SPFx } from "@pnp/sp";
// import "@pnp/sp/webs";
// import "@pnp/sp/lists";
// import "@pnp/sp/items";

// interface IState {
//   ProductNamess: string;
//   Types: string;
//   Budget: number;
//   Duration: string;
//   ProjectHead: string;
//   message: string;
// }

// export default class Inciidents extends React.Component<IInciidentsProps, IState> {

//   private sp: any;

//   constructor(props: IInciidentsProps) {
//     super(props);

//     // ✅ Correct initialization
//     this.sp = spfi().using(SPFx(this.props.context));

//     this.state = {
//       ProductNamess: '',
//       Types: '',
//       Budget: 0,
//       Duration: '',
//       ProjectHead: '',
//       message: ''
//     };
//   }

//   private handleSubmit = async () => {

//     // ✅ Validation
//     if (!this.state.ProductNamess || !this.state.Types || !this.state.Duration) {
//       this.setState({ message: "⚠️ Please fill all required fields" });
//       return;
//     }

//     try {
//       await this.sp.web.lists.getByTitle("DATAMYKL").items.add({
//         ProductNamess: this.state.ProductNamess,
//         Types: this.state.Types,
//         Budget: this.state.Budget,
//         Duration: this.state.Duration,
//         ProjectHead: this.state.ProjectHead
//       });

//       this.setState({
//         message: "✅ Data saved successfully!",
//         ProductNamess: '',
//         Types: '',
//         Budget: 0,
//         Duration: '',
//         ProjectHead: ''
//       });

//     } catch (error) {
//       console.error(error);
//       this.setState({ message: "❌ Error saving data" });
//     }
//   };

//   public render(): React.ReactElement<IInciidentsProps> {

//     return (
//       <section className={styles.container}>

//         <h2 className={styles.title}>MYKL Project Form</h2>

//         <input
//           type="text"
//           placeholder="Product Name"
//           value={this.state.ProductNamess}
//           onChange={(e) => this.setState({ ProductNamess: e.target.value })}
//         />

//         <select
//           value={this.state.Types}
//           onChange={(e) => this.setState({ Types: e.target.value })}
//         >
//           <option value="">Select Type</option>
//           <option value="Cleaning Solutions">Cleaning Solutions</option>
//           <option value="Cement Additive">Cement Additive</option>
//           <option value="Sound Control">Sound Control</option>
//           <option value="Stone Adhesive">Stone Adhesive</option>
//           <option value="Application Tools">Application Tools</option>
//         </select>

//         <input
//           type="number"
//           placeholder="Budget"
//           value={this.state.Budget || ''}
//           onChange={(e) => this.setState({ Budget: Number(e.target.value) })}
//         />

//         <input
//           type="date"
//           value={this.state.Duration}
//           onChange={(e) => this.setState({ Duration: e.target.value })}
//         />

//         <input
//           type="text"
//           placeholder="Project Head"
//           value={this.state.ProjectHead}
//           onChange={(e) => this.setState({ ProjectHead: e.target.value })}
//         />

//         <button onClick={this.handleSubmit}>
//           Submit
//         </button>

//         <p className={styles.message}>{this.state.message}</p>

//       </section>
//     );
//   }
// }


import * as React from 'react';
import styles from './Inciidents.module.scss';
import type { IInciidentsProps } from './IInciidentsProps';

import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

interface IState {
  ProductNamess: string;
  Types: string;
  Budget: number;
  Duration: string;
  ProjectHead: string;
  message: string;
}

export default class Inciidents extends React.Component<IInciidentsProps, IState> {

  private sp: any;

  constructor(props: IInciidentsProps) {
    super(props);

    this.sp = spfi().using(SPFx(this.props.context));

    this.state = {
      ProductNamess: '',
      Types: '',
      Budget: 0,
      Duration: '',
      ProjectHead: '',
      message: ''
    };
  }

  private handleSubmit = async () => {

    if (!this.state.ProductNamess || !this.state.Types || !this.state.Duration) {
      this.setState({ message: "⚠️ Please fill all required fields" });
      return;
    }

    try {
      await this.sp.web.lists.getByTitle("DATAMYKL").items.add({
        Title: this.state.ProductNamess, // SharePoint default column
        ProductNamess: this.state.ProductNamess,
        Types: this.state.Types,
        Budget: this.state.Budget,
        Duration: this.state.Duration,
        ProjectHead: this.state.ProjectHead
      });

      this.setState({
        message: "✅ Data saved successfully!",
        ProductNamess: '',
        Types: '',
        Budget: 0,
        Duration: '',
        ProjectHead: ''
      });

    } catch (error) {
      console.error(error);
      this.setState({ message: "❌ Error saving data" });
    }
  };

  public render(): React.ReactElement<IInciidentsProps> {

    return (
      <section className={styles.container}>

        <h2 className={styles.title}>MYKL Project Form</h2>

        <div className={styles.formGroup}>
          <label className={styles.label}>Product Name</label>
          <input
            className={styles.input}
            value={this.state.ProductNamess}
            onChange={(e) => this.setState({ ProductNamess: e.target.value })}
          />
        </div>

        <div className={styles.formGroup}>
          <label className={styles.label}>Type</label>
          <select
            className={styles.select}
            value={this.state.Types}
            onChange={(e) => this.setState({ Types: e.target.value })}
          >
            <option value="">Select Type</option>
            <option>Cleaning Solutions</option>
            <option>Cement Additive</option>
            <option>Sound Control</option>
            <option>Stone Adhesive</option>
            <option>Application Tools</option>
          </select>
        </div>

        <div className={styles.formGroup}>
          <label className={styles.label}>Budget</label>
          <input
            className={styles.input}
            type="number"
            value={this.state.Budget || ''}
            onChange={(e) => this.setState({ Budget: Number(e.target.value) })}
          />
        </div>

        <div className={styles.formGroup}>
          <label className={styles.label}>Duration</label>
          <input
            className={styles.input}
            type="date"
            value={this.state.Duration}
            onChange={(e) => this.setState({ Duration: e.target.value })}
          />
        </div>

        <div className={styles.formGroup}>
          <label className={styles.label}>Project Head</label>
          <input
            className={styles.input}
            value={this.state.ProjectHead}
            onChange={(e) => this.setState({ ProjectHead: e.target.value })}
          />
        </div>

        <button className={styles.button} onClick={this.handleSubmit}>
          Submit
        </button>

        {this.state.message && (
          <p className={styles.message}>{this.state.message}</p>
        )}

      </section>
    );
  }
}