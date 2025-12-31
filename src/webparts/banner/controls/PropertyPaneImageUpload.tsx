import * as React from 'react';
import * as ReactDom from 'react-dom';
import {
  IPropertyPaneField,
  PropertyPaneFieldType
} from '@microsoft/sp-property-pane';

export interface IPropertyPaneImageUploadProps {
  label: string;
  imageUrl: string;
  onImageUpload: (imageUrl: string) => void;
}

 export interface IPropertyPaneImageUploadInternalProps extends IPropertyPaneImageUploadProps {
  targetProperty: string;
  onRender: (elem: HTMLElement) => void;
  onDispose: (elem: HTMLElement) => void;
  key:string;
}

 class PropertyPaneImageUpload implements IPropertyPaneField<IPropertyPaneImageUploadProps> {
  public type: PropertyPaneFieldType = PropertyPaneFieldType.Custom;
  public targetProperty: string;
  public properties: IPropertyPaneImageUploadInternalProps;
  private elem: HTMLElement;

  constructor(targetProperty: string, properties: IPropertyPaneImageUploadProps,key:string) {
    this.targetProperty = targetProperty;
    this.properties = {
      key:key,
      label: properties.label,
      imageUrl: properties.imageUrl,
      onImageUpload: properties.onImageUpload,
      targetProperty: targetProperty,
      onRender: this.onRender.bind(this),
      onDispose: this.onDispose.bind(this)
    };
  }

  public render(): void {
    if (!this.elem) {
      return;
    }
    this.onRender(this.elem);
  }

  private onDispose(element: HTMLElement): void {
    ReactDom.unmountComponentAtNode(element);
  }

  private onRender(elem: HTMLElement): void {
    if (!this.elem) {
      this.elem = elem;
    }

    const element = React.createElement(PropertyPaneImageUploadComponent, {
      label: this.properties.label,
      imageUrl: this.properties.imageUrl,
      onImageUpload: this.properties.onImageUpload
    });

    ReactDom.render(element, elem);
  }
}

interface IPropertyPaneImageUploadComponentState {
  uploading: boolean;
  error: string;
  imageUrl: string;
}

 class PropertyPaneImageUploadComponent extends React.Component<IPropertyPaneImageUploadProps, IPropertyPaneImageUploadComponentState> {
  private fileInputRef: React.RefObject<HTMLInputElement>;

  constructor(props: IPropertyPaneImageUploadProps) {
    super(props);
    this.fileInputRef = React.createRef();
    this.state = {
      uploading: false,
      error: '',
      imageUrl: props.imageUrl || ''
    };
  }

  private handleFileSelect = (event: React.ChangeEvent<HTMLInputElement>): void => {
    const file = event.target.files?.[0];
    if (!file) return;

    const validTypes = ['image/jpeg', 'image/jpg', 'image/png', 'image/gif'];
    const isValidType = validTypes.indexOf(file.type) !== -1;
    
    if (!isValidType) {
      this.setState({ error: 'Please select a valid image file (JPEG, PNG, or GIF)' });
      return;
    }

    if (file.size > 5 * 1024 * 1024) {
      this.setState({ error: 'File size must be less than 5MB' });
      return;
    }

    this.setState({ uploading: true, error: '' });

    const reader = new FileReader();
    reader.onloadend = () => {
      const base64String = reader.result as string;
      this.setState({ 
        uploading: false, 
        imageUrl: base64String 
      });
      this.props.onImageUpload(base64String);
    };
    reader.onerror = () => {
      this.setState({ 
        uploading: false, 
        error: 'Error reading file. Please try again.' 
      });
    };
    reader.readAsDataURL(file);
  };

  private triggerFileInput = (): void => {
    this.fileInputRef.current?.click();
  };

  private clearImage = (): void => {
    this.setState({ imageUrl: '', error: '' });
    this.props.onImageUpload('');
  };

  public render(): JSX.Element {
    const { label } = this.props;
    const { uploading, error, imageUrl } = this.state;

    return (
      <div style={{ marginTop: '10px' }}>
        <label style={{ 
          display: 'block', 
          marginBottom: '8px',
          fontWeight: 600,
          fontSize: '14px',
          color: '#323130'
        }}>
          {label}
        </label>

        {imageUrl && (
          <div style={{ marginBottom: '10px' }}>
            <img 
              src={imageUrl} 
              alt="Preview" 
              style={{ 
                maxWidth: '100%', 
                maxHeight: '150px',
                border: '1px solid #edebe9',
                borderRadius: '2px'
              }} 
            />
          </div>
        )}

        <input
          ref={this.fileInputRef}
          type="file"
          accept="image/*"
          onChange={this.handleFileSelect}
          style={{ display: 'none' }}
        />

        <div style={{ display: 'flex', gap: '8px', marginBottom: '8px' }}>
          <button
            type="button"
            onClick={this.triggerFileInput}
            disabled={uploading}
            style={{
              backgroundColor: '#0078d4',
              color: 'white',
              border: 'none',
              padding: '6px 16px',
              fontSize: '14px',
              fontWeight: 600,
              borderRadius: '2px',
              cursor: uploading ? 'not-allowed' : 'pointer',
              opacity: uploading ? 0.6 : 1
            }}
          >
            {uploading ? 'Uploading...' : imageUrl ? 'Change Image' : 'Upload Image'}
          </button>

          {imageUrl && !uploading && (
            <button
              type="button"
              onClick={this.clearImage}
              style={{
                backgroundColor: 'white',
                color: '#323130',
                border: '1px solid #8a8886',
                padding: '6px 16px',
                fontSize: '14px',
                fontWeight: 600,
                borderRadius: '2px',
                cursor: 'pointer'
              }}
            >
              Remove
            </button>
          )}
        </div>

        {error && (
          <div style={{
            padding: '8px 12px',
            backgroundColor: '#fde7e9',
            border: '1px solid #a80000',
            borderRadius: '2px',
            color: '#a80000',
            fontSize: '12px',
            marginTop: '8px'
          }}>
            {error}
          </div>
        )}

        <div style={{
          fontSize: '12px',
          color: '#605e5c',
          marginTop: '8px'
        }}>
          Max file size: 5MB. Supported formats: JPEG, PNG, GIF
        </div>
      </div>
    );
  }
}

export function PropertyPaneImageUploadControl(
  targetProperty: string,
  properties: IPropertyPaneImageUploadProps,
  key:string
): IPropertyPaneField<IPropertyPaneImageUploadProps> {
  return new PropertyPaneImageUpload(targetProperty, properties,targetProperty);
}