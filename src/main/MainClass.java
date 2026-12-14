package main;

import com.documentum.fc.client.DfClient;
import com.documentum.fc.client.IDfClient;
import com.documentum.fc.client.IDfSession;
import com.documentum.fc.client.IDfSessionManager;
import com.documentum.fc.common.DfException;
import com.documentum.fc.common.DfLoginInfo;
import com.documentum.fc.common.IDfLoginInfo;

public class MainClass {

	public static void main(String[] args) {
		createSession("ecmdev_db", "dmadmin", "Ecmdctmcoe@July2024");
	}
	
	public static IDfSession createSession(String docbase, String username, String password) {

		IDfSessionManager sessionManager = null;
		IDfSession session = null;

		try {
			IDfClient client = DfClient.getLocalClient();

			sessionManager = client.newSessionManager();

			IDfLoginInfo loginInfo = new DfLoginInfo();
			loginInfo.setUser(username);
			loginInfo.setPassword(password);
			loginInfo.setApplicationToken(password);;

			sessionManager.setIdentity(docbase, loginInfo);

			//System.out.println("Successfully " + sessionManager.getSession(docbase));

			session = sessionManager.getSession(docbase);

			System.out.println("Successfully connected! Server version: " + session.getServerVersion());

		} catch (DfException e) {
			e.printStackTrace();
		} finally {
			if (sessionManager != null && session != null) {
				sessionManager.release(session);
				System.out.println("Session released safely.");
			}
		}
		return session;
	}



}
