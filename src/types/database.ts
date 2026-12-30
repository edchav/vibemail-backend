export type Json =
  | string
  | number
  | boolean
  | null
  | { [key: string]: Json | undefined }
  | Json[]

export type Database = {
  // Allows to automatically instantiate createClient with right options
  // instead of createClient<Database, { PostgrestVersion: 'XX' }>(URL, KEY)
  __InternalSupabase: {
    PostgrestVersion: "17.2"
  }
  public: {
    Tables: {
      accounts: {
        Row: {
          created_at: string
          display_name: string | null
          email: string
          granted_scopes: string
          id: string
          microsoft_user_id: string
          status: string
          token_cache_ciphertext: string | null
          updated_at: string
        }
        ComputedFields: never
        Insert: {
          created_at: string
          display_name?: string | null
          email: string
          granted_scopes: string
          id: string
          microsoft_user_id: string
          status: string
          token_cache_ciphertext?: string | null
          updated_at: string
        }
        Update: {
          created_at?: string
          display_name?: string | null
          email?: string
          granted_scopes?: string
          id?: string
          microsoft_user_id?: string
          status?: string
          token_cache_ciphertext?: string | null
          updated_at?: string
        }
        Relationships: []
      }
      folders: {
        Row: {
          account_id: string
          delta_link: string | null
          display_name: string
          id: string
          initial_synced_at: string | null
          is_hidden: boolean
          last_delta_at: string | null
          parent_folder_id: string | null
          synced: boolean
          synced_from: string | null
          updated_at: string
          well_known_name: string | null
        }
        ComputedFields: never
        Insert: {
          account_id: string
          delta_link?: string | null
          display_name: string
          id: string
          initial_synced_at?: string | null
          is_hidden: boolean
          last_delta_at?: string | null
          parent_folder_id?: string | null
          synced?: boolean
          synced_from?: string | null
          updated_at: string
          well_known_name?: string | null
        }
        Update: {
          account_id?: string
          delta_link?: string | null
          display_name?: string
          id?: string
          initial_synced_at?: string | null
          is_hidden?: boolean
          last_delta_at?: string | null
          parent_folder_id?: string | null
          synced?: boolean
          synced_from?: string | null
          updated_at?: string
          well_known_name?: string | null
        }
        Relationships: [
          {
            foreignKeyName: "folders_account_id_fkey"
            columns: ["account_id"]
            isOneToOne: false
            referencedRelation: "accounts"
            referencedColumns: ["id"]
          },
        ]
      }
      messages: {
        Row: {
          account_id: string
          bcc_recipients: NonNullable<Json>
          body_content: string
          body_content_type: string
          body_preview: string
          categories: string[]
          cc_recipients: NonNullable<Json>
          conversation_id: string | null
          fetched_at: string
          flag_status: string
          from_recipient: Json | null
          has_attachments: boolean
          id: string
          importance: string
          inference_classification: string | null
          internet_message_id: string | null
          is_read: boolean
          last_modified_date_time: string
          parent_folder_id: string
          received_date_time: string
          reply_to: NonNullable<Json>
          sender: Json | null
          sent_date_time: string | null
          subject: string | null
          to_recipients: NonNullable<Json>
          web_link: string | null
        }
        ComputedFields: never
        Insert: {
          account_id: string
          bcc_recipients: NonNullable<Json>
          body_content: string
          body_content_type: string
          body_preview: string
          categories: string[]
          cc_recipients: NonNullable<Json>
          conversation_id?: string | null
          fetched_at: string
          flag_status: string
          from_recipient?: Json | null
          has_attachments: boolean
          id: string
          importance: string
          inference_classification?: string | null
          internet_message_id?: string | null
          is_read: boolean
          last_modified_date_time: string
          parent_folder_id: string
          received_date_time: string
          reply_to: NonNullable<Json>
          sender?: Json | null
          sent_date_time?: string | null
          subject?: string | null
          to_recipients: NonNullable<Json>
          web_link?: string | null
        }
        Update: {
          account_id?: string
          bcc_recipients?: NonNullable<Json>
          body_content?: string
          body_content_type?: string
          body_preview?: string
          categories?: string[]
          cc_recipients?: NonNullable<Json>
          conversation_id?: string | null
          fetched_at?: string
          flag_status?: string
          from_recipient?: Json | null
          has_attachments?: boolean
          id?: string
          importance?: string
          inference_classification?: string | null
          internet_message_id?: string | null
          is_read?: boolean
          last_modified_date_time?: string
          parent_folder_id?: string
          received_date_time?: string
          reply_to?: NonNullable<Json>
          sender?: Json | null
          sent_date_time?: string | null
          subject?: string | null
          to_recipients?: NonNullable<Json>
          web_link?: string | null
        }
        Relationships: [
          {
            foreignKeyName: "messages_account_id_fkey"
            columns: ["account_id"]
            isOneToOne: false
            referencedRelation: "accounts"
            referencedColumns: ["id"]
          },
          {
            foreignKeyName: "messages_folder_fkey"
            columns: ["account_id", "parent_folder_id"]
            isOneToOne: false
            referencedRelation: "folders"
            referencedColumns: ["account_id", "id"]
          },
        ]
      }
      sync_states: {
        Row: {
          account_id: string
          catch_up_requested_at: string | null
          catch_up_started_at: string | null
          client_state_hash: string | null
          folders_delta_link: string | null
          initial_synced_at: string | null
          root_folder_id: string | null
          subscription_expires_at: string | null
          subscription_id: string | null
          updated_at: string
        }
        ComputedFields: never
        Insert: {
          account_id: string
          catch_up_requested_at?: string | null
          catch_up_started_at?: string | null
          client_state_hash?: string | null
          folders_delta_link?: string | null
          initial_synced_at?: string | null
          root_folder_id?: string | null
          subscription_expires_at?: string | null
          subscription_id?: string | null
          updated_at: string
        }
        Update: {
          account_id?: string
          catch_up_requested_at?: string | null
          catch_up_started_at?: string | null
          client_state_hash?: string | null
          folders_delta_link?: string | null
          initial_synced_at?: string | null
          root_folder_id?: string | null
          subscription_expires_at?: string | null
          subscription_id?: string | null
          updated_at?: string
        }
        Relationships: [
          {
            foreignKeyName: "sync_states_account_id_fkey"
            columns: ["account_id"]
            isOneToOne: true
            referencedRelation: "accounts"
            referencedColumns: ["id"]
          },
        ]
      }
      webhook_deliveries: {
        Row: {
          account_id: string
          id: string
          received_at: string
        }
        ComputedFields: never
        Insert: {
          account_id: string
          id: string
          received_at: string
        }
        Update: {
          account_id?: string
          id?: string
          received_at?: string
        }
        Relationships: [
          {
            foreignKeyName: "webhook_deliveries_account_id_fkey"
            columns: ["account_id"]
            isOneToOne: false
            referencedRelation: "accounts"
            referencedColumns: ["id"]
          },
        ]
      }
    }
    Views: {
      [_ in never]: never
    }
    Functions: {
      replace_folder_messages: {
        Args: {
          p_account_id: string
          p_folder_id: string
          p_messages: Json
          p_synced_from: string
        }
        Returns: undefined
      }
      store_folder_tree: {
        Args: {
          p_account_id: string
          p_folders: Json
          p_new_link: string
          p_old_link: string
          p_root_folder_id: string
        }
        Returns: boolean
      }
      upsert_messages: {
        Args: { p_account_id: string; p_messages: Json }
        Returns: undefined
      }
    }
    Enums: {
      [_ in never]: never
    }
    CompositeTypes: {
      [_ in never]: never
    }
  }
}

type DatabaseWithoutInternals = Omit<Database, "__InternalSupabase">

type DefaultSchema = DatabaseWithoutInternals[Extract<keyof Database, "public">]

export type Tables<
  DefaultSchemaTableNameOrOptions extends
    | keyof (DefaultSchema["Tables"] & DefaultSchema["Views"])
    | { schema: keyof DatabaseWithoutInternals },
  TableName extends (DefaultSchemaTableNameOrOptions extends {
    schema: keyof DatabaseWithoutInternals
  }
    ? keyof (DatabaseWithoutInternals[DefaultSchemaTableNameOrOptions["schema"]]["Tables"] &
        DatabaseWithoutInternals[DefaultSchemaTableNameOrOptions["schema"]]["Views"])
    : never) = never,
> = DefaultSchemaTableNameOrOptions extends {
  schema: keyof DatabaseWithoutInternals
}
  ? (DatabaseWithoutInternals[DefaultSchemaTableNameOrOptions["schema"]]["Tables"] &
      DatabaseWithoutInternals[DefaultSchemaTableNameOrOptions["schema"]]["Views"])[TableName] extends {
      Row: infer R
    }
    ? R
    : never
  : DefaultSchemaTableNameOrOptions extends keyof (DefaultSchema["Tables"] &
        DefaultSchema["Views"])
    ? (DefaultSchema["Tables"] &
        DefaultSchema["Views"])[DefaultSchemaTableNameOrOptions] extends {
        Row: infer R
      }
      ? R
      : never
    : never

export type TablesInsert<
  DefaultSchemaTableNameOrOptions extends
    | keyof DefaultSchema["Tables"]
    | { schema: keyof DatabaseWithoutInternals },
  TableName extends (DefaultSchemaTableNameOrOptions extends {
    schema: keyof DatabaseWithoutInternals
  }
    ? keyof DatabaseWithoutInternals[DefaultSchemaTableNameOrOptions["schema"]]["Tables"]
    : never) = never,
> = DefaultSchemaTableNameOrOptions extends {
  schema: keyof DatabaseWithoutInternals
}
  ? DatabaseWithoutInternals[DefaultSchemaTableNameOrOptions["schema"]]["Tables"][TableName] extends {
      Insert: infer I
    }
    ? I
    : never
  : DefaultSchemaTableNameOrOptions extends keyof DefaultSchema["Tables"]
    ? DefaultSchema["Tables"][DefaultSchemaTableNameOrOptions] extends {
        Insert: infer I
      }
      ? I
      : never
    : never

export type TablesUpdate<
  DefaultSchemaTableNameOrOptions extends
    | keyof DefaultSchema["Tables"]
    | { schema: keyof DatabaseWithoutInternals },
  TableName extends (DefaultSchemaTableNameOrOptions extends {
    schema: keyof DatabaseWithoutInternals
  }
    ? keyof DatabaseWithoutInternals[DefaultSchemaTableNameOrOptions["schema"]]["Tables"]
    : never) = never,
> = DefaultSchemaTableNameOrOptions extends {
  schema: keyof DatabaseWithoutInternals
}
  ? DatabaseWithoutInternals[DefaultSchemaTableNameOrOptions["schema"]]["Tables"][TableName] extends {
      Update: infer U
    }
    ? U
    : never
  : DefaultSchemaTableNameOrOptions extends keyof DefaultSchema["Tables"]
    ? DefaultSchema["Tables"][DefaultSchemaTableNameOrOptions] extends {
        Update: infer U
      }
      ? U
      : never
    : never

export type Enums<
  DefaultSchemaEnumNameOrOptions extends
    | keyof DefaultSchema["Enums"]
    | { schema: keyof DatabaseWithoutInternals },
  EnumName extends (DefaultSchemaEnumNameOrOptions extends {
    schema: keyof DatabaseWithoutInternals
  }
    ? keyof DatabaseWithoutInternals[DefaultSchemaEnumNameOrOptions["schema"]]["Enums"]
    : never) = never,
> = DefaultSchemaEnumNameOrOptions extends {
  schema: keyof DatabaseWithoutInternals
}
  ? DatabaseWithoutInternals[DefaultSchemaEnumNameOrOptions["schema"]]["Enums"][EnumName]
  : DefaultSchemaEnumNameOrOptions extends keyof DefaultSchema["Enums"]
    ? DefaultSchema["Enums"][DefaultSchemaEnumNameOrOptions]
    : never

export type CompositeTypes<
  PublicCompositeTypeNameOrOptions extends
    | keyof DefaultSchema["CompositeTypes"]
    | { schema: keyof DatabaseWithoutInternals },
  CompositeTypeName extends (PublicCompositeTypeNameOrOptions extends {
    schema: keyof DatabaseWithoutInternals
  }
    ? keyof DatabaseWithoutInternals[PublicCompositeTypeNameOrOptions["schema"]]["CompositeTypes"]
    : never) = never,
> = PublicCompositeTypeNameOrOptions extends {
  schema: keyof DatabaseWithoutInternals
}
  ? DatabaseWithoutInternals[PublicCompositeTypeNameOrOptions["schema"]]["CompositeTypes"][CompositeTypeName]
  : PublicCompositeTypeNameOrOptions extends keyof DefaultSchema["CompositeTypes"]
    ? DefaultSchema["CompositeTypes"][PublicCompositeTypeNameOrOptions]
    : never

export const Constants = {
  public: {
    Enums: {},
  },
} as const
