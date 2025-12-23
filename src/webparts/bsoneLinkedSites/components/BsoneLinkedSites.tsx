import * as React from 'react';
import styles from './BsoneLinkedSites.module.scss';

export interface IBsoneLinkedSitesProps {
  sites: any[];
}

export default class BsoneLinkedSites extends React.Component<IBsoneLinkedSitesProps> {

  public render(): React.ReactElement<IBsoneLinkedSitesProps> {

    const { sites } = this.props;

    return (
      <section className={styles.bsoneLinkedSites}>
        <h3>Linked Sites</h3>

        {sites.length === 0 && (
          <div>No related sites found.</div>
        )}

        {sites.length > 0 && (
          <ul className={styles.siteList}>
            {sites.map((site, index) => (
              <li key={index}>
                <a
                  href={site.bsoneSiteUrl}
                  target="_blank"
                  rel="noopener noreferrer"
                >
                  {site.bsoneSiteTitle}
                </a>
              </li>
            ))}
          </ul>
        )}
      </section>
    );
  }
}
