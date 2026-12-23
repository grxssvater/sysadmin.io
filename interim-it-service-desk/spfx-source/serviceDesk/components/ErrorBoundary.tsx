import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType } from '@fluentui/react';

export interface IErrorBoundaryProps {
  children: React.ReactNode;
  fallbackMessage?: string;
  onReset?: () => void;
}

export interface IErrorBoundaryState {
  hasError: boolean;
  error?: Error;
}

export default class ErrorBoundary extends React.Component<IErrorBoundaryProps, IErrorBoundaryState> {
  public constructor(props: IErrorBoundaryProps) {
    super(props);
    this.state = { hasError: false };
  }

  public static getDerivedStateFromError(error: Error): IErrorBoundaryState {
    return { hasError: true, error };
  }

  public componentDidCatch(error: Error, errorInfo: React.ErrorInfo): void {
    console.error('ServiceDesk ErrorBoundary caught error:', error, errorInfo);
  }

  public render(): React.ReactNode {
    if (this.state.hasError) {
      return (
        <div style={{ padding: 16 }}>
          <MessageBar messageBarType={MessageBarType.error}>
            <strong>An unexpected error occurred while rendering this view.</strong>
            <p style={{ margin: '6px 0' }}>{this.state.error?.message || this.props.fallbackMessage || 'Please reload the section.'}</p>
            <DefaultButton
              text="Reset View"
              onClick={() => {
                this.setState({ hasError: false, error: undefined });
                if (this.props.onReset) this.props.onReset();
              }}
              style={{ marginTop: 8 }}
            />
          </MessageBar>
        </div>
      );
    }
    return this.props.children;
  }
}
