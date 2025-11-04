import * as React from 'react';
import styles from './values.module.scss';
import type { IValuesProps } from './IValuesProps';

export default class Values extends React.Component<IValuesProps> {
  public render(): React.ReactElement<IValuesProps> {
    return (
      <div className={styles.values__container}>
        <h2>Values</h2>
        <div className={styles.values__block}>
          {["Excellence", "Respect", "Integrity", "People-Oriented"].map(value => (
            <div className={styles.values__items} key={value}>
              <label>{value}</label>
            </div>
          ))}
        </div>
      </div>
    );
  }
}
