import type { IMyDayData, ITask } from '../models/myDay';

/**
 * Contract for supplying My Day data. Implemented by the live
 * `GraphMyDayDataService` and by `MockMyDayDataService` (tests, visual harness
 * and offline demos). Both return the same `IMyDayData` view models.
 */
export interface IMyDayDataService {
  /**
   * Returns the aggregated My Day data. `now` defines "today" for calendar
   * windows and lets the mock resolve relative times deterministically.
   */
  getMyDay(now?: Date): Promise<IMyDayData>;

  /**
   * Saves a task check-off back to its source (Planner) and returns the
   * updated task. Optional: the mock keeps check-offs local.
   */
  setTaskCompleted?(task: ITask, completed: boolean): Promise<ITask>;
}
