import "@fontsource-variable/geist";
import { invoke } from "@tauri-apps/api/core";
import { listen } from "@tauri-apps/api/event";

/** What the ghost is carrying: the tab's name and whether it was the showing one. */
interface DragGhostState {
  name: string;
  active: boolean;
}

const name = document.getElementById("name");

function draw(state: DragGhostState) {
  if (!name) return;
  name.textContent = state.name;
  document.body.classList.toggle("active", state.active);
}

// The state is put down before this window is made, and again on every later
// drag: read it once for the first, and take the rest as they come.
void invoke<DragGhostState | null>("drag_ghost_state").then((state) => {
  if (state) draw(state);
});
void listen<DragGhostState>("drag-ghost", (event) => draw(event.payload));
