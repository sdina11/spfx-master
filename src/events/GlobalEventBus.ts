import { createEventBus } from 'ts-event-bus';
import { GroupChangeEvents } from './GlobalEvents';
export const GroupChangeEventBus = createEventBus({
    events: GroupChangeEvents
});

export default GroupChangeEventBus;