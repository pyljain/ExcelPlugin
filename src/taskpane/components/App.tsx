import * as React from "react";
import { makeStyles } from "@fluentui/react-components";
import { ChatContainer } from "./chat/ChatContainer";

interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
  },
});

const App: React.FC<AppProps> = () => {
  const styles = useStyles();

  return (
    <div className={styles.root}>
      <ChatContainer />
    </div>
  );
};

export default App;
