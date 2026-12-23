import { TicketService } from '../domain/tickets';
export interface IServiceDeskProps {
  ticketService: TicketService;
  description: string;
  userDisplayName: string;
  currentUserEmail?: string;
}
