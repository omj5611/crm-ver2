import { PreApplicantManagementPage } from './PreApplicantManagementPage';
import type { MemberWorkspace } from '../services/memberManagement';

type FormalApplicantManagementPageProps = {
  workspace: MemberWorkspace;
  currentUser?: {
    id: string;
    name: string;
    brand: string | null;
    organization: string | null;
  } | null;
  onOpenMemberDetailTab?: (memberId: string, memberName: string) => void;
};

export function FormalApplicantManagementPage({
  workspace,
  currentUser,
  onOpenMemberDetailTab,
}: FormalApplicantManagementPageProps) {
  return (
    <PreApplicantManagementPage
      workspace={workspace}
      applicationType="formal"
      currentUser={currentUser}
      onOpenMemberDetailTab={onOpenMemberDetailTab}
    />
  );
}
