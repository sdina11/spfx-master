import { slot } from 'ts-event-bus';
export const GroupChangeEvents = {
    groupChanged: slot<string>()
};