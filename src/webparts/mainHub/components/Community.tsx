import * as React from 'react';
import styles from './Community.module.scss';
import type { ICommunityProps } from './ICommunityProps';
import { spfi, SPFI } from '@pnp/sp';
import { SPFx } from '@pnp/sp/presets/all';
import '@pnp/sp/webs';
import '@pnp/sp/folders';
import '@pnp/sp/files';

interface ICommunityState {
  latestImageUrl: string | null;
  lastModified: number | null;
}

export default class Community extends React.Component<ICommunityProps, ICommunityState> {
  private sp: SPFI;
  private _refreshInterval?: number;

  constructor(props: ICommunityProps) {
    super(props);
    this.state = {
      latestImageUrl: null,
      lastModified: null,
    };
    this.sp = spfi().using(SPFx(this.props.context));
  }

  public async componentDidMount(): Promise<void> {
    await this._getLatestCommunityImage();

    // Optional auto-refresh every 5 min (you can reduce to 1 min for testing)
    this._refreshInterval = window.setInterval(
      () => this._getLatestCommunityImage(),
      5 * 60 * 1000
    );
  }

  public componentWillUnmount(): void {
    if (this._refreshInterval) {
      window.clearInterval(this._refreshInterval);
    }
  }

  private async _getLatestCommunityImage(): Promise<void> {
    try {
      const folderPath = 'SiteAssets/Communities';

      const files = await this.sp.web
        .getFolderByServerRelativePath(folderPath)
        .files.select('Name', 'TimeLastModified', 'ServerRelativeUrl')
        .orderBy('TimeLastModified', false)
        .top(1)();

      console.log('Fetched community files:', files);

      if (!files || files.length === 0) {
        console.warn('⚠️ No files found in Communities folder.');
        return;
      }

      const latestFile = files[0];
      const fileModified = new Date(latestFile.TimeLastModified).getTime();

      // ✅ Handle absolute URL correctly (avoid double /sites)
      let baseUrl = this.props.context.pageContext.web.absoluteUrl;
      const serverRelUrl = latestFile.ServerRelativeUrl;

      // If ServerRelativeUrl already contains '/sites/...', strip duplicate part
      if (serverRelUrl.startsWith('/sites/') && baseUrl.includes('/sites/')) {
        const sitePath = baseUrl.substring(baseUrl.indexOf('/sites/'));
        baseUrl = baseUrl.replace(sitePath, '');
      }

      // ✅ Cache-busting query based on modified time
      const latestUrl = `${baseUrl}${serverRelUrl}?v=${fileModified}`;

      // ✅ Only update state if file is new or modified
      if (this.state.lastModified !== fileModified) {
        console.log('🆕 New or updated image detected:', latestUrl);
        this.setState({
          latestImageUrl: latestUrl,
          lastModified: fileModified,
        });
      } else {
        console.log('✅ No change detected, keeping existing image.');
      }
    } catch (error) {
      console.error('❌ Error fetching latest community image:', error);
    }
  }

  public render(): React.ReactElement<ICommunityProps> {
    const { latestImageUrl } = this.state;

    return (
      <div className={styles.communities__container}>
        {latestImageUrl ? (
          <img
            src={latestImageUrl}
            alt="Community"
            style={{
              maxWidth: '100%',
              height: 'auto',
              borderRadius: '8px',
              transition: 'opacity 0.3s ease-in-out',
            }}
          />
        ) : (
          <p>Loading latest community image...</p>
        )}
      </div>
    );
  }
}
