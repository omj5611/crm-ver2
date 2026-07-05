import { createClient, type SupabaseClient } from '@supabase/supabase-js';

export type Database = {
  public: {
    Tables: {
      users: {
        Row: {
          id: string;
          created_at?: string | null;
          email: string | null;
          name: string | null;
          phone: string | null;
          position?: string | null;
          role: string | null;
          brand: string | null;
          organization: string | null;
          company_id: string | null;
          tag: string | null;
          memos: unknown;
          status?: string | null;
          metadata?: unknown;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      instructors: {
        Row: {
          id: string;
          phone: string;
          user_id: string | null;
          name: string | null;
          status: string;
          created_at: string;
          updated_at: string;
          email: string | null;
          birth: string | null;
          brand: string | null;
          regions: string[];
          fields: string[];
          resume_url: string | null;
          resume_file: unknown;
          education_level: string | null;
          educations: unknown;
          careers: unknown;
          attachments: unknown;
          memos: unknown;
          company_id: string | null;
          tag: string | null;
          ncs: boolean;
          ncs_field: string | null;
          is_instructor: boolean;
          is_mentor: boolean;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      instructor_programs: {
        Row: {
          id: string;
          instructor_id: string;
          program_id: string;
          created_at: string;
          role: string;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      companies: {
        Row: {
          id: string;
          business_no: string;
          user_id: string | null;
          name: string | null;
          status: string;
          created_at: string;
          updated_at: string;
          address: string | null;
          insured_count: string | null;
          description: string | null;
          revenue: string | null;
          industry: string[] | null;
          homepage: string | null;
          manager_name: string | null;
          manager_phone: string | null;
          manager_email: string | null;
          marketing_agreed: boolean;
          intern_metadata: unknown;
          documents: unknown;
          brand: string | null;
          industry_main: string | null;
          industry_sub: string[] | null;
          managers: unknown;
          tag: string | null;
          memos?: unknown;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      businesses: {
        Row: {
          id: string;
          created_at: string | null;
          updated_at: string | null;
          brand: string | null;
          name: string;
          overview: string | null;
          ministries: string[] | null;
          agencies: string[] | null;
          start_date: string | null;
          end_date: string | null;
          budget: number | string | null;
          manager_ids: string[] | null;
          target_groups: string[] | null;
          author_id: string | null;
          memos: unknown;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      business_options: {
        Row: {
          id: string;
          type: string;
          label: string;
          sort_order: number;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      banner_settings: {
        Row: {
          id: string;
          brand: string;
          type: string;
          pc_width: number | null;
          pc_height: number | null;
          mo_width: number | null;
          mo_height: number | null;
          created_at: string | null;
          updated_at: string | null;
          pc_max_width: number | null;
          mo_max_width: number | null;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      banners: {
        Row: {
          id: string;
          created_at: string | null;
          title: string | null;
          subtitle: string | null;
          image_url: string | null;
          mobile_image_url: string | null;
          link: string | null;
          brand: string;
          title_mobile: string | null;
          is_draft: boolean;
          is_hidden: boolean;
          type: string;
          display_start_at: string | null;
          display_end_at: string | null;
          view_count: number;
          updated_at: string | null;
          author_name: string | null;
          author_team: string | null;
          bottom_text: string | null;
          image_only: boolean;
          is_always_visible: boolean;
          content: unknown;
          is_archived: boolean;
          linked_program_id: string | null;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      applications: {
        Row: {
          id: string;
          name: string | null;
          phone: string | null;
          user_id: string | null;
          program_id: string | null;
          brand: string | null;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      programs: {
        Row: {
          id: string;
          name: string | null;
          title: string | null;
          program_name: string | null;
          course_name: string | null;
          brand: string | null;
          business_id: string | null;
          is_archived: boolean | null;
          created_at: string | null;
          updated_at: string | null;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      faqs: {
        Row: {
          id: string;
          brand: string;
          type: string | null;
          name: string | null;
          items: unknown;
          created_at: string;
          updated_at: string;
          author_team: string | null;
          is_hidden: boolean | null;
          author_name: string | null;
          is_archived: boolean;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
      faq_categories: {
        Row: {
          id: string;
          brand: string;
          name: string;
          created_at: string;
          updated_at: string | null;
          author_name: string | null;
          author_team: string | null;
          type: string | null;
          sort_order: number | null;
          faq_id: string | null;
        };
        Insert: Record<string, unknown>;
        Update: Record<string, unknown>;
        Relationships: [];
      };
    };
    Views: Record<string, never>;
    Functions: Record<string, never>;
    Enums: Record<string, never>;
    CompositeTypes: Record<string, never>;
  };
};

const supabaseUrl = import.meta.env.VITE_SUPABASE_URL;
const supabaseAnonKey = import.meta.env.VITE_SUPABASE_ANON_KEY;

export const isSupabaseConfigured = Boolean(supabaseUrl && supabaseAnonKey);

let supabaseClient: SupabaseClient<Database> | null = null;

export function getSupabaseClient() {
  if (!supabaseUrl || !supabaseAnonKey) {
    throw new Error('Supabase environment variables are missing. Check VITE_SUPABASE_URL and VITE_SUPABASE_ANON_KEY.');
  }

  if (!supabaseClient) {
    supabaseClient = createClient<Database>(supabaseUrl, supabaseAnonKey, {
      auth: {
        persistSession: true,
        autoRefreshToken: true,
      },
    });
  }

  return supabaseClient;
}
