import React, { ReactElement } from 'react';

interface TabProps {
  id: string;
  label: string;
  children: React.ReactNode;
}

export const Tabs = ({ activeTab, onChange, children }: { activeTab: string, onChange: (id: string) => void, children: React.ReactNode }) => {
  const childrenArray = React.Children.toArray(children) as ReactElement<TabProps>[];
  return (
    <div className="tabs">
      <div className="tab-list">
        {childrenArray.map((child) => (
          <button
            key={child.props.id}
            className={child.props.id === activeTab ? 'active' : ''}
            onClick={() => onChange(child.props.id)}
          >
            {child.props.label}
          </button>
        ))}
      </div>
      <div className="tab-content">
        {childrenArray.find((child) => child.props.id === activeTab)}
      </div>
    </div>
  );
};

export const Tab = ({ children }: { children: React.ReactNode; id: string; label: string }) => <>{children}</>;
