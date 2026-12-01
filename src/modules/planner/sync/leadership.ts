import { plannerDates } from "./dates.ts";
import type { PlannerBoard, PlannerTask } from "./types.ts";

export interface LeadershipCard {
  id: string;
  title: string;
  bucket: string;
  start: string | null;
  finish: string | null;
}

export interface LeadershipView {
  included: string[];
  cards: LeadershipCard[];
  meetingCards: Array<{ id: string; title: string }>;
  taskCount: number;
}

export function leadershipView(board: PlannerBoard): LeadershipView {
  const included = ["In Progress", "Review and Assessment"];
  const tasks = board.tasks.filter((task) => !task.parentId);
  const bucketNames = new Map<string | undefined, string>(board.buckets.map((bucket) => [bucket.id.toLowerCase(), bucket.name]));
  const bucketFor = (task: PlannerTask) => bucketNames.get(task.bucketId?.toLowerCase());
  const meetingCards = tasks.filter((task) => bucketFor(task) === "Meetings").map((task) => ({ id: task.id, title: task.name }));
  const cards = included.flatMap((bucket) =>
    tasks
      .filter((task) => bucketFor(task) === bucket)
      .map((task) => ({ id: task.id, title: task.name, bucket, ...plannerDates(task) }))
      .sort((a, b) => (a.start ?? "9999").localeCompare(b.start ?? "9999") || a.title.localeCompare(b.title))
  );
  return { included, cards, meetingCards, taskCount: tasks.length };
}
