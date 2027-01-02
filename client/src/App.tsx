import { Toaster } from "@/components/ui/sonner";
import { TooltipProvider } from "@/components/ui/tooltip";
import NotFound from "@/pages/NotFound";
import { lazy, Suspense, useEffect } from "react";
import { toast } from "sonner";
import { Route, Router as WouterRouter, Switch } from "wouter";
import ErrorBoundary from "./components/ErrorBoundary";
import { loginErrorMessage } from "./const";
import { ThemeProvider } from "./contexts/ThemeContext";

const UpdatePage = lazy(() => import("./pages/UpdatePage"));
const ProjectsPage = lazy(() => import("./pages/ProjectsPage"));
const ProjectPage = lazy(() => import("./pages/ProjectPage"));
const InspectionPage = lazy(() => import("./pages/InspectionPage"));

function PageFallback() {
  return (
    <div className="flex min-h-screen items-center justify-center">
      <div className="hazard-thin h-1 w-24 animate-pulse" />
    </div>
  );
}

function Router() {
  return (
    <WouterRouter base={import.meta.env.BASE_URL.replace(/\/$/, "")}>
      <Suspense fallback={<PageFallback />}>
        <Switch>
          <Route path={"/"} component={ProjectsPage} />
          <Route path={"/actualizar"} component={UpdatePage} />
          <Route path={"/proyecto/:id"} component={ProjectPage} />
          <Route path={"/proyecto/:id/inspeccion/:iid"} component={InspectionPage} />
          <Route path={"/404"} component={NotFound} />
          <Route component={NotFound} />
        </Switch>
      </Suspense>
    </WouterRouter>
  );
}

function App() {
  useEffect(() => {
    const message = loginErrorMessage();
    if (message) toast.error(message);
  }, []);

  return (
    <ErrorBoundary>
      <ThemeProvider defaultTheme="light">
        <TooltipProvider>
          <Toaster />
          <Router />
        </TooltipProvider>
      </ThemeProvider>
    </ErrorBoundary>
  );
}

export default App;
