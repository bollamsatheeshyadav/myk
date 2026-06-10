import * as React from 'react';
import styles from './Display.module.scss';
import type { IDisplayProps } from './IDisplayProps';

import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp/behaviors/spfx";

import "@pnp/sp/webs";
import "@pnp/sp/files";
import "@pnp/sp/folders";

interface IImageItem {
  url: string;
  title: string;
}

interface IState {
  images: IImageItem[];
  currentIndex: number;
  displayText: string; // ✅ NEW
}

export default class Display extends React.Component<IDisplayProps, IState> {

  private sp: SPFI;
  private intervalId: number | undefined;
  private typingTimer: number | undefined; // ✅ NEW

  constructor(props: IDisplayProps) {
    super(props);

    this.sp = spfi().using(SPFx(this.props.context));

    this.state = {
      images: [],
      currentIndex: 0,
      displayText: "" // ✅ NEW
    };
  }

  public componentDidMount(): void {
    this.loadImages();
  }

  public componentWillUnmount(): void {
    this.stopAutoSlide();

    if (this.typingTimer) {
      clearInterval(this.typingTimer);
    }
  }

  private async loadImages() {
    try {
      const folderPath = this.props.folderPath;

      const files = await this.sp.web
        .getFolderByServerRelativePath(folderPath)
        .files
        .select("ServerRelativeUrl", "ListItemAllFields/Title")
        .expand("ListItemAllFields")();

      const imageData = files.map((file: any) => ({
        url: file.ServerRelativeUrl,
        title: file.ListItemAllFields?.Title || "No Title"
      }));

      this.setState({ images: imageData }, () => {

        if (imageData.length > 0) {
          this.startTyping(imageData[0].title);
        }

        // ✅ Start slider AFTER data load
        this.startAutoSlide();
      });

    } catch (error) {
      console.error("Error:", error);
    }
  }

  // ✅ AUTO SLIDE
  private startAutoSlide(): void {
    this.intervalId = window.setInterval(() => {

      this.setState(prevState => {

        const nextIndex =
          prevState.currentIndex === prevState.images.length - 1
            ? 0
            : prevState.currentIndex + 1;

        // ✅ Start typing for next slide
        this.startTyping(prevState.images[nextIndex]?.title || "");

        return { currentIndex: nextIndex };

      });

    }, 8000);
  }

  private stopAutoSlide(): void {
    if (this.intervalId) {
      clearInterval(this.intervalId);
    }
  }

  // ✅ TYPEWRITER EFFECT
  private startTyping(text: string): void {

    if (this.typingTimer) {
      clearInterval(this.typingTimer);
    }

    let i = 0;

    this.setState({ displayText: "" });

    this.typingTimer = window.setInterval(() => {

      if (i < text.length) {
        this.setState(prev => ({
          displayText: prev.displayText + text.charAt(i)
        }));
        i++;
      } else {
        clearInterval(this.typingTimer);
      }

    }, 50); // speed
  }

  private nextSlide = (): void => {
    this.stopAutoSlide();

    this.setState(prevState => {
      const nextIndex =
        prevState.currentIndex === prevState.images.length - 1
          ? 0
          : prevState.currentIndex + 1;

      this.startTyping(prevState.images[nextIndex]?.title || "");

      return { currentIndex: nextIndex };
    });
  };

  private prevSlide = (): void => {
    this.stopAutoSlide();

    this.setState(prevState => {
      const prevIndex =
        prevState.currentIndex === 0
          ? prevState.images.length - 1
          : prevState.currentIndex - 1;

      this.startTyping(prevState.images[prevIndex]?.title || "");

      return { currentIndex: prevIndex };
    });
  };

  public render(): React.ReactElement<IDisplayProps> {

    const { images, currentIndex, displayText } = this.state;

    return (
      <section className={styles.wrapper}>

        {images.length === 0 && <p>No images found</p>}

        <div className={styles.slider}>

          <div
            className={styles.slides}
            style={{
              transform: `translateX(-${currentIndex * 100}%)`
            }}
          >
            {images.map((item, index) => (
              <div className={styles.slide} key={index}>

                <img
                  src={item.url}
                  alt={`Slide ${index}`}
                  onError={(e: any) => (e.target.style.display = "none")}
                />

                {/* ✅ TYPEWRITER TEXT */}
                <div className={styles.caption}>
                  {index === currentIndex ? displayText : ""}
                </div>

              </div>
            ))}
          </div>

          <button className={styles.prev} onClick={this.prevSlide}>❮</button>
          <button className={styles.next} onClick={this.nextSlide}>❯</button>

        </div>
      </section>
    );
  }
}









// import * as React from 'react';
// import styles from './Display.module.scss';
// import type { IDisplayProps } from './IDisplayProps';

// import { spfi, SPFI } from "@pnp/sp";
// import { SPFx } from "@pnp/sp/behaviors/spfx";

// import "@pnp/sp/webs";
// import "@pnp/sp/files";
// import "@pnp/sp/folders";

// interface IImageItem {
//   url: string;
//   title: string;
// }

// interface IState {
//   images: IImageItem[];
//   currentIndex: number;
//   displayText: string;
// }

// export default class Display extends React.Component<IDisplayProps, IState> {

//   private sp: SPFI;
//   private intervalId: number | undefined;
//   private typingTimer: number | undefined;

//   constructor(props: IDisplayProps) {
//     super(props);

//     this.sp = spfi().using(SPFx(this.props.context));

//     this.state = {
//       images: [],
//       currentIndex: 0,
//       displayText: ""
//     };
//   }

//   public componentDidMount(): void {
//     this.loadImages();
//   }

//   public componentWillUnmount(): void {
//     if (this.intervalId) clearInterval(this.intervalId);
//     if (this.typingTimer) clearInterval(this.typingTimer);
//   }

//   private async loadImages() {
//     try {
//       const files = await this.sp.web
//         .getFolderByServerRelativePath(this.props.folderPath)
//         .files
//         .select("ServerRelativeUrl", "ListItemAllFields/Title")
//         .expand("ListItemAllFields")();

//       const imageData = files.map((file: any) => ({
//         url: file.ServerRelativeUrl,
//         title: file.ListItemAllFields?.Title || "No Title"
//       }));

//       this.setState({ images: imageData }, () => {
//         if (imageData.length > 0) {
//           this.startTyping(imageData[0].title);
//           this.startAutoSlide();
//         }
//       });

//     } catch (error) {
//       console.error("Error loading images:", error);
//     }
//   }

//   private startAutoSlide(): void {
//     this.intervalId = window.setInterval(() => {

//       this.setState(prev => {
//         const nextIndex =
//           prev.currentIndex === prev.images.length - 1 ? 0 : prev.currentIndex + 1;

//         this.startTyping(prev.images[nextIndex]?.title || "");

//         return { currentIndex: nextIndex };
//       });

//     }, 5000);
//   }

//   private startTyping(text: string): void {

//     if (this.typingTimer) clearInterval(this.typingTimer);

//     let i = 0;
//     this.setState({ displayText: "" });

//     this.typingTimer = window.setInterval(() => {

//       if (i < text.length) {
//         this.setState(prev => ({
//           displayText: prev.displayText + text.charAt(i)
//         }));
//         i++;
//       } else {
//         if (this.typingTimer) clearInterval(this.typingTimer);
//       }

//     }, 50);
//   }

//   private nextSlide = () => {
//     if (this.intervalId) clearInterval(this.intervalId);

//     this.setState(prev => {
//       const nextIndex =
//         prev.currentIndex === prev.images.length - 1 ? 0 : prev.currentIndex + 1;

//       this.startTyping(prev.images[nextIndex]?.title || "");

//       return { currentIndex: nextIndex };
//     });
//   };

//   private prevSlide = () => {
//     if (this.intervalId) clearInterval(this.intervalId);

//     this.setState(prev => {
//       const prevIndex =
//         prev.currentIndex === 0 ? prev.images.length - 1 : prev.currentIndex - 1;

//       this.startTyping(prev.images[prevIndex]?.title || "");

//       return { currentIndex: prevIndex };
//     });
//   };

//   public render(): React.ReactElement<IDisplayProps> {

//     const { images, currentIndex, displayText } = this.state;

//     return (
//       <section className={styles.wrapper}>

//         {images.length === 0 && <p>No images found</p>}

//         <div className={styles.slider}>

//           <div className={styles.slides}>

//             {images.map((item, index) => (
//               <div
//                 key={index}
//                 className={`${styles.slide} ${index === currentIndex ? styles.activeSlide : ""}`}
//               >

//                 <img
//                   src={item.url}
//                   alt={item.title}
//                   onError={(e: any) => (e.target.style.display = "none")}
//                 />

//                 <div className={styles.caption}>
//                   {index === currentIndex && (
//                     <div className={styles.heroText}>
//                       {displayText}
//                     </div>
//                   )}
//                 </div>

//               </div>
//             ))}

//           </div>

//           <button className={styles.prev} onClick={this.prevSlide}>❮</button>
//           <button className={styles.next} onClick={this.nextSlide}>❯</button>

//         </div>
//       </section>
//     );
//   }
// }