import { TicketService } from '../../serviceDesk/domain/tickets';

export interface IServiceDeskOperationsProps {
  description: string;
  ticketService: TicketService;
  userDisplayName?: string;
  currentUserEmail?: string;
}
