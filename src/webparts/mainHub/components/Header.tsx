import * as React from 'react';
import styles from './Header.module.scss';
import { IHeaderProps } from './IHeaderProps';

import logo from '../assets/img/AHG-logo.svg';


export const Header: React.FC<IHeaderProps> = () => (
  <header className={styles.header}>
    <div className={styles.logo}>
      <img src={logo} alt="" />
    </div>
    <nav>
      <ul>
        <li>
          <a href="index.html" className={styles.active}>Main Hub</a>
        </li>
        <li>
          <a href="#">Departments Hub</a>
          <div className={styles.dropMenu}>
            <a href="../hr-hub.html">HR Hub</a>
            <a href="#">IT Hub</a>
          </div>
        </li>
      </ul>
    </nav>
  </header>
);
