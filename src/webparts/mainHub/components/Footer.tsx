import * as React from 'react';
import styles from './Footer.module.scss';
import { IFooterProps } from './IFooterProps';

export const Footer: React.FC<IFooterProps> = () => (
  <footer className={styles.footer}>
    <p>
      © Arts House Group. All Rights Reserved.
    </p>
  </footer>
);
