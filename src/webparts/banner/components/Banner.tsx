import * as React from 'react';
import { IBannerProps } from './IBannerProps';
import styles from './Banner.module.scss';

export interface IBannerState {
  uploading: boolean;
  uploadError: string;
}

class Banner extends React.Component<IBannerProps, IBannerState> {
  
  private fileInputRef: React.RefObject<HTMLInputElement>;

  constructor(props: IBannerProps) {
    super(props);
    this.fileInputRef = React.createRef();
    this.state = {
      uploading: false,
      uploadError: ''
    };
  }

  private _handleFileSelect = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const file = event.target.files?.[0];
    if (!file) return;

    // Validate file type
    const validTypes = ['image/jpeg', 'image/jpg', 'image/png', 'image/gif'];
    const isValidType = validTypes.indexOf(file.type) !== -1;
    if (!isValidType) {
      this.setState({ uploadError: 'Please select a valid image file (JPEG, PNG, or GIF)' });
      return;
    }

    // Validate file size (5MB max)
    if (file.size > 5 * 1024 * 1024) {
      this.setState({ uploadError: 'File size must be less than 5MB' });
      return;
    }

    this.setState({ uploading: true, uploadError: '' });

    // Convert to base64 for preview (in production, you'd upload to SharePoint library)
    const reader = new FileReader();
    reader.onloadend = () => {
      const base64String = reader.result as string;
      this.props.onImageUpload(base64String);
      this.setState({ uploading: false });
    };
    reader.onerror = () => {
      this.setState({ 
        uploading: false, 
        uploadError: 'Error reading file. Please try again.' 
      });
    };
    reader.readAsDataURL(file);
  };

  private _triggerFileInput = (): void => {
    this.fileInputRef.current?.click();
  };

  public render(): React.ReactElement<IBannerProps> {
    const { welcomeMessage, userName, imageUrl, imageHeight, imageWidth } = this.props;
    const { uploading, uploadError } = this.state;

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
            <div className={styles.textContent}>
              <h1 className={styles.welcomeMessage}>
                {welcomeMessage}
              </h1>
              <h2 className={styles.userName}>
                {userName}
              </h2>
            </div>

            <div className={styles.uploadSection}>
              <input
                ref={this.fileInputRef}
                type="file"
                accept="image/*"
                onChange={this._handleFileSelect}
                style={{ display: 'none' }}
              />
              <button 
                className={styles.uploadButton}
                onClick={this._triggerFileInput}
                disabled={uploading}
              >
                {uploading ? 'Uploading...' : 'Upload Image'}
              </button>
              
              {uploadError && (
                <div className={styles.errorMessage}>
                  {uploadError}
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
    );
  }
}

export default Banner;