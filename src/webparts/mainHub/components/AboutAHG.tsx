import * as React from 'react';
import styles from './AboutAHG.module.scss';
import type { IAboutAHGProps } from './IAboutAHGProps';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

interface IAboutAHGState {
  items: { Title: string; Description: string }[];
}

export default class AboutAHG extends React.Component<IAboutAHGProps, IAboutAHGState> {
  constructor(props: IAboutAHGProps) {
    super(props);
    this.state = {
      items: []
    };
  }

  public componentDidMount(): void {
    this._getAboutAHGData();
  }

  private _getAboutAHGData(): void {
    const listUrl = `${this.props.siteUrl}/_api/web/lists/getbytitle('AboutArtsHouseGroup')/items?$select=Title,Description`;

    this.props.spHttpClient
      .get(listUrl, SPHttpClient.configurations.v1)
      .then((response: SPHttpClientResponse) => {
        if (!response.ok) throw new Error('Error fetching list items');
        return response.json();
      })
      .then((data) => {
        this.setState({ items: data.value });
      })
      .catch((error) => {
        console.error('Error fetching AboutAHG list data:', error);
      });
  }

  public render(): React.ReactElement<IAboutAHGProps> {
    const { items } = this.state;

    return (
      <div className={styles.aboutAHG__container}>
        <h2>About Arts House Group</h2>

        <div className={styles.aboutAHG__block}>
          {items.length > 0 ? (
            items.map((item) => (
              <div className={styles.aboutAHG__items} key={item.Title}>
                <h3>{item.Title}</h3>
                <p>{item.Description}</p>
              </div>
            ))
          ) : (
            <p>Loading information...</p>
          )}
        </div>
      </div>
    );
  }
}
