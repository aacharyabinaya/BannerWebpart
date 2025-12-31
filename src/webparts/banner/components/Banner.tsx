import * as React from 'react';
import { IBannerProps } from './IBannerProps';
import styles from './Banner.module.scss';

export default class Banner extends React.Component<IBannerProps> {

  public render(): React.ReactElement<IBannerProps> {
    const { welcomeMessage, userName, imageUrl, imageHeight, imageWidth } = this.props;

    return (
      <div className={styles.banner}>
        <div 
          className={styles.container}
          style={{
            height: imageUrl ? `${imageHeight}px` : 'auto',
            width: `${imageWidth}%`
          }}
        >
          {imageUrl && (
            <img 
              src={imageUrl} 
              alt="Banner" 
              className={styles.bannerImage}
            />
          )}
          
          <div className={styles.contentOverlay}>
            {(welcomeMessage || userName) && (
              <div className={styles.textContent}>
                {welcomeMessage && (
                  <h1 className={styles.welcomeMessage}>
                    {welcomeMessage} {userName}
                  </h1>
                )}
                {/* {userName && (
                  <h2 className={styles.userName}>
                    
                  </h2>
                )} */}
              </div>
            )}
          </div>
        </div>
      </div>
    );
  }
}