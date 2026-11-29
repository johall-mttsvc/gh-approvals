import { Component, type ErrorInfo, type ReactNode } from "react";

import { FullScreenError } from "./FullScreen";

interface Props {
  children: ReactNode;
}

interface State {
  error: unknown;
}

export class ErrorBoundary extends Component<Props, State> {
  state: State = { error: undefined };

  static getDerivedStateFromError(error: unknown): State {
    return { error };
  }

  componentDidCatch(error: unknown, info: ErrorInfo) {
    console.error("Unhandled render error", error, info.componentStack);
  }

  render() {
    if (this.state.error !== undefined) {
      return <FullScreenError error={this.state.error} />;
    }
    return this.props.children;
  }
}
