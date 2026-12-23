import * as React from 'react';
import { UserAdminDetails } from '../domain/tickets';

export default function UserAdminSummary({ userAdminAccount, userAdminAction, userAdminVerification }: UserAdminDetails): React.ReactElement | undefined {
  if (!userAdminAccount) return undefined;
  return (
    <dl aria-label="User administration details">
      <dt>Account</dt><dd>{userAdminAccount}</dd>
      {userAdminAction && <><dt>Action requested</dt><dd>{userAdminAction}</dd></>}
      {userAdminVerification && <><dt>Verification details</dt><dd>{userAdminVerification}</dd></>}
    </dl>
  );
}
