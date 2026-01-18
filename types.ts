
import React from 'react';

export type Category = string;

export interface ApplicationTemplate {
  id: string;
  title: string;
  category: Category;
  content: string;
  description: string;
  isUserCreated?: boolean;
}

export interface SidebarItem {
  name: string;
  id: Category;
  icon: React.ReactNode;
}
