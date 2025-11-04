import * as React from "react";
import styles from "./QuickLinks.module.scss";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";
import { IQuickLinksProps } from "./IQuickLinks.Props";

export interface IQuickLinkItem {
  Title: string;
  IconUrl: string;
  LinkUrl: string;
  Order: number;
  IsActive: boolean;
  Tooltip?: string; // 🟢 Added Tooltip field
}

export interface IQuickLinksState {
  links: IQuickLinkItem[];
  loading: boolean;
}

export default class QuickLinks extends React.Component<IQuickLinksProps, IQuickLinksState> {
  constructor(props: IQuickLinksProps) {
    super(props);
    this.state = {
      links: [],
      loading: true,
    };
  }

  public componentDidMount(): void {
    this._loadQuickLinks();
  }

  private _loadQuickLinks(): void {
    const { spHttpClient, siteUrl } = this.props;

    if (!spHttpClient || !siteUrl) {
      console.warn("SPHttpClient or siteUrl not provided.");
      this.setState({ links: [], loading: false });
      return;
    }

    const listName = "QuickLinks";
    const url = `${siteUrl}/_api/web/lists/getbytitle('${listName}')/items?$select=Title,URL,ImageUrl,DisplayOrder,IsActive,ToolTip`;

    spHttpClient
      .get(url, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => response.json())
      .then((data) => {
        if (!data.value || !Array.isArray(data.value)) {
          console.log("Unexpected data from SharePoint list.");
          this.setState({ links: [], loading: false });
          return;
        }

        const links: IQuickLinkItem[] = data.value
          .filter((item: any) => item.IsActive)
          .map((item: any) => ({
            Title: item.Title || "",
            IconUrl: item.ImageUrl?.Url || "",
            LinkUrl: item.URL?.Url || "#",
            Order: item.DisplayOrder || 0,
            IsActive: item.IsActive || false,
            Tooltip: item.ToolTip || "", // 🟢 Get tooltip text
          }))
          .sort((a:any, b:any) => a.Order - b.Order);

        this.setState({ links, loading: false });
      })
      .catch((error) => {
        console.error("Error fetching Quick Links:", error);
        this.setState({ links: [], loading: false });
      });
  }

  public render(): React.ReactElement<IQuickLinksProps> {
    const { links, loading } = this.state;

    return (
      <div className={styles.quicklinks__container}>
        <h2>Quick Links</h2>

        {loading ? (
          <div>Loading...</div>
        ) : links.length === 0 ? (
          <div>No active links found.</div>
        ) : (
          <div className={styles.quicklinks__block}>
            {links.map((link) => (
              <div className={styles.tooltipWrapper} key={link.Title}>
                <a
                  href={link.LinkUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                  className={styles.quicklinks__items}
                >
                  {link.IconUrl && <img src={link.IconUrl} alt={link.Title} />}
                  <label>{link.Title}</label>
                </a>
                {link.Tooltip && (
                  <span className={styles.tooltipText}>{link.Tooltip}</span>
                )}
              </div>
            ))}
          </div>
        )}
      </div>
    );
  }
}


















// import * as React from "react";
// import styles from "./QuickLinks.module.scss";
// import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";
// import { IQuickLinksProps } from "./IQuickLinks.Props";

// export interface IQuickLinkItem {
//   Title: string;
//   IconUrl: string;
//   LinkUrl: string;
//   Order: number;
//   IsActive: boolean;
// }

// export interface IQuickLinksState {
//   links: IQuickLinkItem[];
//   loading: boolean;
// }

// export default class QuickLinks extends React.Component<IQuickLinksProps, IQuickLinksState> {
//   constructor(props: IQuickLinksProps) {
//     super(props);
//     this.state = {
//       links: [],
//       loading: true,
//     };
//   }

//   public componentDidMount(): void {
//     this._loadQuickLinks();
//   }

//   private _loadQuickLinks(): void {
//     const { spHttpClient, siteUrl } = this.props;

//     if (!spHttpClient || !siteUrl) {
//       console.warn("SPHttpClient or siteUrl not provided.");
//       this.setState({ links: [], loading: false });
//       return;
//     }

//     const listName = "QuickLinks"; // SharePoint list name
//     const url = `${siteUrl}/_api/web/lists/getbytitle('${listName}')/items?$select=Title,URL,ImageUrl,DisplayOrder,IsActive`;

//     spHttpClient
//       .get(url, SPHttpClient.configurations.v1)
//       .then((response: SPHttpClientResponse) => response.json())
//       .then((data) => {
//         if (!data.value || !Array.isArray(data.value)) {
//           console.log("Unexpected data from SharePoint list.");
//           this.setState({ links: [], loading: false });
//           return;
//         }

//         const links: IQuickLinkItem[] = data.value
//           .filter((item: any) => item.IsActive) // Only active links
//           .map((item: any) => ({
//             Title: item.Title || "",
//             IconUrl: item.ImageUrl?.Url || "", // For Hyperlink type, update ImageUrl column name
//             LinkUrl: item.URL?.Url || "#", // For Hyperlink type, update URL column name
//             Order: item.DisplayOrder || 0, // Update DisplayOrder column name
//             IsActive: item.IsActive || false, // Ensure active status is checked
//           }))
//           .sort((a: any, b: any) => a.Order - b.Order); // Sort based on DisplayOrder

//         this.setState({ links, loading: false });
//       })
//       .catch((error) => {
//         console.error("Error fetching Quick Links:", error);
//         this.setState({ links: [], loading: false });
//       });
//   }

//   public render(): React.ReactElement<IQuickLinksProps> {
//     const { links, loading } = this.state;

//     return (
//       <div className={styles.quicklinks__container}>
//         <h2>Quick Links</h2>

//         {loading ? (
//           <div>Loading...</div>
//         ) : links.length === 0 ? (
//           <div>No active links found.</div>
//         ) : (
//           <div className={styles.quicklinks__block}>
//             {links.map((link) => (
//               <a
//                 href={link.LinkUrl}
//                 target="_blank"
//                 rel="noopener noreferrer"
//                 key={link.Title}
//                 className={styles.quicklinks__items}
//               >
//                 {link.IconUrl && <img src={link.IconUrl} alt={link.Title} />}
//                 <label>{link.Title}</label>
//               </a>
//             ))}
//           </div>
//         )}
//       </div>
//     );
//   }
// }
