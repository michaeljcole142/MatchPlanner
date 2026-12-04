package statsProcessor;
/**/
import java.util.*;

import com.google.api.client.auth.oauth2.Credential;
import com.google.api.client.extensions.java6.auth.oauth2.AuthorizationCodeInstalledApp;
import com.google.api.client.extensions.jetty.auth.oauth2.LocalServerReceiver;
import com.google.api.client.googleapis.auth.oauth2.GoogleAuthorizationCodeFlow;
import com.google.api.client.googleapis.auth.oauth2.GoogleClientSecrets;
import com.google.api.client.http.javanet.NetHttpTransport;
import com.google.api.client.json.JsonFactory;
import com.google.api.client.json.gson.GsonFactory;
import com.google.api.client.util.store.FileDataStoreFactory;
import com.google.api.services.sheets.v4.Sheets;
import com.google.api.services.sheets.v4.SheetsScopes;
import com.google.api.services.sheets.v4.model.CellData;
import com.google.api.services.sheets.v4.model.RowData;
import com.google.api.services.sheets.v4.model.ValueRange;

import java.io.FileNotFoundException;
import java.io.IOException;
import java.io.InputStream;
import java.io.InputStreamReader;


public class PAHSGoogleSheetsExtractor {
    private static final String APPLICATION_NAME = "Google Sheets API Java Quickstart";
    private static final JsonFactory JSON_FACTORY = GsonFactory.getDefaultInstance();
    private static final String TOKENS_DIRECTORY_PATH = "tokens";

    /**
     * Global instance of the scopes required by this quickstart.
     * If modifying these scopes, delete your previously saved tokens/ folder.
     */
    private static final List<String> SCOPES = Collections.singletonList(SheetsScopes.SPREADSHEETS);
    private static final String CREDENTIALS_FILE_PATH = "./credentials.json";

    /**
     * Creates an authorized Credential object.
     * @param HTTP_TRANSPORT The network HTTP Transport.
     * @return An authorized Credential object.
     * @throws IOException If the credentials.json file cannot be found.
     */
    private static Credential getCredentials(final NetHttpTransport HTTP_TRANSPORT) throws IOException {
        // Load client secrets.
        InputStream in = HSGoogleSheetsExtractor.class.getResourceAsStream(CREDENTIALS_FILE_PATH);
        if (in == null) {
            throw new FileNotFoundException("Resource not found: " + CREDENTIALS_FILE_PATH);
        }
        GoogleClientSecrets clientSecrets = GoogleClientSecrets.load(JSON_FACTORY, new InputStreamReader(in));

        // Build flow and trigger user authorization request.
        GoogleAuthorizationCodeFlow flow = new GoogleAuthorizationCodeFlow.Builder(
                HTTP_TRANSPORT, JSON_FACTORY, clientSecrets, SCOPES)
                .setDataStoreFactory(new FileDataStoreFactory(new java.io.File(TOKENS_DIRECTORY_PATH)))
                .setAccessType("offline")
                .build();
        LocalServerReceiver receiver = new LocalServerReceiver.Builder().setPort(8888).build();
        return new AuthorizationCodeInstalledApp(flow, receiver).authorize("user");
    }

/*  */



/**
 * This class is used to extract information that is in track format that
 * was copied into excel.  
 * 1) results
 * 2) roster
 * 3) last year results
 */ 
 
	private static String DNP_TOKEN="DNP";
	private static String WEIGHIN_TOKEN="Weigh-ins";
	private static String DATE_TOKEN="Date";
	private static String MATCHES_TOKEN="Matches";
	private static String DASHBOARD_TOKEN="Dashboard";
	private static String TIE_BREAKING_TOKEN="Tie Breaking";
	private static String SUMMARY_TOKEN="Summary";
	private static String WEIGHTS_TOKEN="Weights";
	private static String DUAL_FOOTER_TOKEN="Team Score:";
	private static String DUAL_FOOTER_USP="USP";
	private static String FORFEIT_TOKEN="For.";
	private static String DEC_TOKEN="Dec";
	private static String SV_TOKEN="SV-1";
	private static String TB_TOKEN="TB-1";
	private static String UTB_TOKEN="UTB";
	private static String MD_TOKEN="MD";
	private static String FALL_TOKEN="Fall";
	private static String M_FOR_TOKEN="M.";
	private static String INJ_TOKEN="Inj.";
	private static String DEF_TOKEN="Def.";
	private static String TECH_TOKEN="TF";
	private static String DQ_TOKEN="DQ";
	private static String NC_TOKEN="NC";
	private static String TEAMS_TOKEN="Teams";
	private static String DIVISIONS_TOKEN="Divisions";
	private static String WRESTLERS_TOKEN="Wrestlers";
	private static String MORE_TOKEN="More";
	private static String UNKNOWN_TOKEN="Unknown";
	private static String ROSTER_NAME_TOKEN="Name";
	private static String ROSTER_CLASS_TOKEN="Class";
	private static String DUALS_TOKEN="Duals";
	private static String OFFICIAL_TOKEN="Official:";
	private static String WINNING_TEAM_TOKEN="winning team"; 
	private static String CLICK_HERE_TOKEN="Click here to get a direct"; 
	private static String GENDER_M_TOKEN="M";
	private static String GENDER_F_TOKEN="F";
	private static String GRADE_FR_TOKEN="Fr.";
	private static String GRADE_SO_TOKEN="So.";
	private static String GRADE_JR_TOKEN="Jr.";
	private static String GRADE_SR_TOKEN="Sr.";
	private static String DOUBLE_FORFEIT_TOKEN="Double Forfeit";
	private static String BYE_TOKEN="received a bye";
	private static String VS_TOKEN=" vs.";
	private static String WEIGHT_TOKEN="Weight";
	
	/*
	 * Prestige Tokens.
	 */
	private static String CH_PIGTAILS = "Pigtails";
	private static String CH_R1_TOKEN = "Championship Round 1";
	private static String CH_R1_2_TOKEN = "Champ. Round 1";
	private static String PRELIMS_TOKEN = "Preliminaries";
	private static String QRTRS_TOKEN = "Championship Quarterfinals";
	private static String QRTRS2_TOKEN = "Quarterfinals";
	private static String SEMIS_TOKEN = "Championship Semifinals";
	private static String SEMIS2_TOKEN = "Semifinals";
	private static String FINALS_TOKEN = "Championship Finals";
	private static String FINALS2_TOKEN = "1st Place Match";
	private static String CONS_3_4_TOKEN = "Third Place";
	private static String CONS_3_4_2_TOKEN = "3rd Place Match";
	private static String CONS_R1_TOKEN = "Consolation Round 1";
	private static String CONS_R1_2_TOKEN = "Cons. Round 1";
	private static String CONS_SEMI_TOKEN = "Consolation Semifinals";
	private static String CONS_SEMI2_TOKEN = "Cons. Semis";
	private static String CONS_5_6_TOKEN = "Fifth Place";
	private static String CONS_5_6_2_TOKEN = "5th Place Match";
	private static String CH_R2_TOKEN = "Championship Round 2";
	private static String CH_R2_2_TOKEN = "Champ. Round 2";
	
	private static String CONS_R4_TOKEN = "Consolation Round 4";
	private static String CONS_R5_TOKEN = "Consolation Round 5";
	private static String CONS_7_8_TOKEN = "Seventh Place";
	private static String CONS_7_8_2_TOKEN = "7th Place Match";
	private static String CONS_R2_TOKEN = "Consolation Round 2";
	private static String CONS_R2_2_TOKEN = "Cons. Round 2";
	private static String CONS_R3_TOKEN = "Consolation Round 3";
	private static String CONS_R3_2_TOKEN = "Cons. Round 3";
	private static String CONS_QUARTERS = "Cons. Quarters";
	

	private static String DISTRICTS_TOKEN = "District";
	private static String DISTRICTS_TOKEN_D11_AAA = "District 11 AAA";
	private static String DISTRICTS_TOKEN_D11_AA = "District 11 AA";
	private static String DISTRICTS_TOKEN_D2_AAA = "District 2 AAA";
	private static String DISTRICTS_TOKEN_D2_AA = "District 2 AA";
	private static String DISTRICTS_TOKEN_D1_AAA_SN = "District 1 AAA Section North";
	private static String DISTRICTS_TOKEN_D1_AA_SN = "District 1 AA Section North";
	private static String DISTRICTS_TOKEN_D1_AAA_SW = "District 1 AAA Section West";
	private static String DISTRICTS_TOKEN_D1_AAA_SE = "District 1 AAA Section East";
	private static String DISTRICTS_TOKEN_D7_AAA_SE = "District 7 AAA Section East";
	private static String DISTRICTS_TOKEN_D1_AA_112 = "District 1/12 AA";
	private static String DISTRICTS_TOKEN_D6_AA = "District 6 AA";
	private static String DISTRICTS_TOKEN_D10_AA = "District 10 AA";
	private static String DISTRICTS_TOKEN_D3_AA = "District 3 AA";
	private static String DISTRICTS_TOKEN_D3_AAA_S3 = "District 3 AAA Section 3";
	private static String DISTRICTS_TOKEN_D12_AAA = "District 12 AAA";
	private static String DISTRICTS_TOKEN_D1_AAA_SS = "District 1 AAA Section South";
	private static String DISTRICTS_TOKEN_D1_AAA_SC = "District 1 AAA Section Central";
	private static String DISTRICTS_TOKEN_D1_AA = "District 1 AA";

	
	private static String REGIONS_TOKEN = "Regional";
	private static String REGIONS_TOKEN_NE_AAA = "North East AAA Regional";
	private static String REGIONS_TOKEN_NE_AA = "North East AA Regional";
	private static String REGIONS_TOKEN_NW_AA = "North West AA Regional";
	private static String REGIONS_TOKEN_SE_AAA = "South East AAA Regional";
	private static String REGIONS_TOKEN_SE_AA = "South East AA Regional";
	private static String REGIONS_TOKEN_SW_AAA = "South West AAA Regional";
	private static String REGIONS_TOKEN_SC_AAA = "South Central AAA Regional";
	
	private static String REGIONS_TOKEN_SW_AA = "South West AA Regional";
	
	private static String STATES_TOKEN="Championships";
	private static String STATES_TOKEN_PIAA_AAA = "PIAA AAA Championships";
	private static String STATES_TOKEN_PIAA_AA = "PIAA AA Championships";
	/*
	 * PAW Tokens
	 */
	private static String DISTRICTS_TOKEN_PAW = "District";
	private static String REGIONS_TOKEN_PAW = "Regional";
	private static String STATES_TOKEN_PAW="Championships";
	private static String PIAA_TOKEN_PAW="PIAA";
	/*
	 * PAW Rounds
	 */
	private static String PIGTAILS_PAW = "Pigtails";
	private static String PRELIMINARIES_PAW = "Preliminaries";
	private static String CHAMPIONSHIP_R1_PAW = "Championship Round 1";
	private static String CHAMPIONSHIP_R2_PAW = "Championship Round 2";
	private static String CHAMPIONSHIP_R3_PAW = "Championship Round 3";
	private static String CHAMPIONSHIP_R4_PAW = "Championship Round 4";
	private static String CHAMPIONSHIP_QTRS_PAW = "Championship Quarterfinals";
	private static String CHAMPIONSHIP_SEMI_PAW = "Championship Semifinals";
	private static String CHAMPIONSHIP_FINALS_PAW = "Championship Finals";
	private static String FIFTH_PAW = "Fifth Place";
	private static String THIRD_PAW = "Third Place";
	private static String SEVENTH_PAW = "Seventh Place";

	private static String CONSOLATION_R1_PAW = "Consolation Round 1";
	private static String CONSOLATION_R2_PAW = "Consolation Round 2";
	private static String CONSOLATION_R3_PAW = "Consolation Round 3";
	private static String CONSOLATION_R4_PAW = "Consolation Round 4";
	private static String CONSOLATION_SEMIS_PAW = "Consolation Semifinals";
	/*
	 * PAW bout results
	 */
	private static String REG_DECISION_PAW=" dec. ";
	private static String MAJOR_DECISION_PAW=" maj. dec. ";
	private static String TECH_FALL_PAW=" won by tech. fall over ";
	private static String PIN_PAW=" pinned ";
	private static String INJ_DEFAULT_PAW=" won by inj. default over ";
	private static String DISQ_PAW=" won by disq. over ";
	private static String FORFEIT_PAW=" won by forfeit over ";
	
	private static String END_OF_EVENT_PAW=" wrestlers in bold.";
	private static String LOCATION_HEADER_PAW="at ";
	private static String TEAM_STANDINGS_TITLE_PAW="Team Standings";
	private static String COMLETE_TOURNAMENT_RESULTS_LINK_PAW="Complete tournament results";
	private static String COMLETE_INTERACTIVE_BRACKETS_LINK_PAW="Complete interactive brackets/results";
	
	
	
	
	
	
	private static String SHEET_RESULTS="Results";
	private static String SHEET_LAST_YEAR_RESULTS="LastYearResults";
	private static String SHEET_LAST_YEAR_RESULTS_PAW="LastYearResultsPAW";
	private static String SHEET_RESULTS_PAW="ResultsPAW";

	private static String SHEET_WEIGHIN_HISTORY="WeighInHistory";
	private static String SHEET_ROSTER="Roster";
	private static String SHEET_LASTYEAR_ROSTER="LastYearRoster";

	private static String SHEET_LASTYEAR_ROSTER_PAW="LastYearRosterPAW";

	private static String SHEET_PRESTIGE_LAST_YEAR="PrestigeLastYear";
	private static String SHEET_PRESTIGE_2_YEAR="Prestige2YrsAgo";
	private static String SHEET_PRESTIGE_3_YEAR="Prestige3YrsAgo";
	private static String SHEET_SEEDING_PRESTIGE="SeedingPrestige";
	private static String SHEET_SEEDING_PRESTIGE_MASTER="SeedingPrestigeMaster";
	private static String SHEET_TRACK_CALIBER_POINTS="TrackCaliberPoints";
	
	private String sheetId;
	private String team;
    private int rowNumAt;
	private boolean verbose=true;
	private Sheets service;

	
    public PAHSGoogleSheetsExtractor(String t, String sid) {
		setTeam(t);
		setSheetId(sid);
	    try {
	    	final NetHttpTransport HTTP_TRANSPORT = new com.google.api.client.http.javanet.NetHttpTransport();
//	    	final NetHttpTransport HTTP_TRANSPORT = GoogleNetHttpTransport.newTrustedTransport();
//	    	service = new Sheets.Builder(HTTP_TRANSPORT, JSON_FACTORY, getCredentials(HTTP_TRANSPORT))
//	                .setApplicationName(APPLICATION_NAME)
//	                .build();
	    	Sheets.Builder s2 = new Sheets.Builder(HTTP_TRANSPORT, JSON_FACTORY, getCredentials(HTTP_TRANSPORT));
	    	s2.setApplicationName(APPLICATION_NAME);
	        service = s2.build();
	    } catch (Exception e) { 
	    	System.out.println("ERROR->" + e.toString());
	    }
	}
    private Sheets getService() { return service; }
    
	public String getSheetId() { return sheetId; }
	public String getTeam() { return team; }
	
	public void setSheetId(String sid) { sheetId = sid; }
	public void setTeam(String t) { team = t; }
	
	private boolean isADual(String eventString) {
		String[] tokens = eventString.split(" vs. ");
		if ( tokens.length == 2 ) {
			return true;
		}
		return false;
	}
	private Bout extractDualMatch(String mString,String weight) throws ExcelExtractorException {
		int x = 0x00A0;
		char c = (char) x;
		Bout theBout = new Bout();
		theBout.setWeight(weight);
		String matchString = new String(mString);
        String cc = c  + "";
		matchString = matchString.replaceAll(cc," ");
	
		String[] tokens = matchString.split ( " over ");
		
		if ( tokens.length != 2 ) {
			if ( matchString.equals(DOUBLE_FORFEIT_TOKEN) ) {
				return null;
			}
			throw new ExcelExtractorException ("split on over failed for " + matchString,rowNumAt);
		}
		String firstString = tokens[0];
		String secondString = tokens[1];
		firstString=firstString.trim();
		secondString=secondString.trim();	
		int teamLocal = firstString.indexOf('(');
		String wrestler1 = firstString.substring(0,teamLocal-1);
        wrestler1=wrestler1.trim();
		String team1 = firstString.substring(teamLocal+1,firstString.length() - 1);
		team1=team1.trim();		
		
		String result="";
		if ( secondString.contains(") (" ) ) {
			teamLocal=secondString.indexOf(") (");
			result = secondString.substring(teamLocal+3,secondString.length() -1);
		} else {
			teamLocal= secondString.lastIndexOf('(');
			result = secondString.substring(teamLocal+1,secondString.length() -1);
		}
		
		theBout.setResult(result);
		
		String secondString2 = secondString.substring(0,teamLocal);
		secondString2=secondString2.trim();
	    String team2="";
		String wrestler2="";
		if ( result.equals(FORFEIT_TOKEN) ) {
			if ( ! secondString2.equals(UNKNOWN_TOKEN) ) {
				System.out.println("secondString2->" + secondString2);
				throw new ExcelExtractorException("Hit fft exception",rowNumAt);
		    }
			wrestler2=secondString2;
		} else {
  		  teamLocal = secondString2.indexOf('(');
  		  System.out.println("-->" + secondString2);
		  wrestler2 = secondString2.substring(0,teamLocal-1);
		  wrestler2=wrestler2.trim();
		  team2 = secondString2.substring(teamLocal+1,secondString2.length());
		  team2=team2.trim();
		}

		String[] res = result.split(" ");

		System.out.println("res is" + result);
		result = res[0];
		
		if ( result.equals(FORFEIT_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.FFT);
		} else if ( result.equals(FALL_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.FALL) ;
		} else if ( result.equals(TECH_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.TECH);
		} else if ( result.equals(MD_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.MD) ;
		} else if ( result.equals(DEC_TOKEN) || result.equals(SV_TOKEN) || result.equals(TB_TOKEN) || result.equals(UTB_TOKEN) ) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.DEC);
		} else if ( result.equals(DQ_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.DQ);
		} else if ( result.equals(INJ_TOKEN) || result.equals(DEF_TOKEN)  ) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.INJ);
		} else if ( result.equals(M_FOR_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.MFFT);
		} else {
			throw new ExcelExtractorException( "Unknown match result type encountered... <" + result + ">",rowNumAt );
		}
	
		if ( team1.equals(team) ) {
			theBout.setMainName(wrestler1);
			theBout.setMainTeam(team1);
			theBout.setWin();
			theBout.setOpponentName(wrestler2);
			theBout.setOpponentTeam(team2);
		} else if (team2.equals(team) ) {
			theBout.setMainName(wrestler2);
			theBout.setMainTeam(team2);
			theBout.setLoss();
			theBout.setOpponentName(wrestler1);
			theBout.setOpponentTeam(team1);
		} else if ( result.equals(FORFEIT_TOKEN) ) {
			return null;
		} else if ( result.contains(DOUBLE_FORFEIT_TOKEN) ) {
			return null;
		} else {
			throw new ExcelExtractorException("ERROR " + team + " not equal to " + team1 + " or " + team2,rowNumAt);
		}	
	
		return theBout;
	}
	private Bout extractTourneyMatch(String mString, String weight) throws ExcelExtractorException {
		return extractTourneyMatchOverride(mString,weight,false);
	}
	private Bout extractTourneyMatchOverride(String mString, String weight,Boolean ignoreTeams) throws ExcelExtractorException {
	
System.out.println("mString->" + mString);
		int x = 0x00A0;
		char c = (char) x;
		
		String matchString = new String(mString);
        String cc = c  + "";
		matchString = matchString.replaceAll(cc," ");
	
	    Bout theBout = new Bout();
		theBout.setWeight(weight);
		String[] tokens = matchString.split ( " over ");
		
		/* if it split on " over " it is a match.  If not, check to see if it is a bye and skip. */
		if ( tokens.length != 2 ) {
	        if ( matchString.contains(BYE_TOKEN) ) {
			  /*
               * This is a bye record.
               */
               verboseMessage("At a bye record");
              return null;
			} else if ( matchString.contains(DOUBLE_FORFEIT_TOKEN) ) {
				verboseMessage("at a Double Forfeit");
				return null;
			} else if ( matchString.contains(VS_TOKEN) ) {
				verboseMessage("at a vs match that never happened");
				return null;
            } else {
                throw new ExcelExtractorException("processing an unexpected format of tourney match record <" + mString + ">",rowNumAt);
			}			  
		}
		/* If you got here it is a match record. */
		String firstString = tokens[0];
		String secondString = tokens[1];
		firstString=firstString.trim();
		secondString=secondString.trim();
	
		/* firstString still needs the round extracted from it. */
		if ( !firstString.contains(" - ") ) {
			throw new ExcelExtractorException ("found a tourney record without a round on it.  <" + mString + ">",rowNumAt);
		} 
		int i = firstString.indexOf(" - ");

		String roundString = firstString.substring(0,i);
	    theBout.setRound(roundString);		
		firstString=firstString.substring(i+2);
	 
		int teamLocal = firstString.indexOf('(');
		String wrestler1 = firstString.substring(0,teamLocal-1);
        wrestler1=wrestler1.trim();
		String team1 = firstString.substring(teamLocal+1,firstString.length() - 1);
		team1=team1.trim();		
		
		teamLocal = secondString.lastIndexOf('(');
		String result = secondString.substring(teamLocal+1,secondString.length() -1);
		
		theBout.setResult(result);
		
		String secondString2 = secondString.substring(0,teamLocal);
		secondString2=secondString2.trim();
		
	    String team2="";
		String wrestler2="";
		String[] res = result.split(" ");
		if ( result.equals(FORFEIT_TOKEN) ) {
			verboseMessage("hit fft in tourney ");
			/* don't mess with result. */
		} else {
			result=res[0];
		}
		
  		teamLocal = secondString2.indexOf('(');

        if ( teamLocal < 0 && secondString2.equals(UNKNOWN_TOKEN) && result.equals(FORFEIT_TOKEN) ) {
			/* there is no second wrestler. */
			wrestler2="";			//wrestler2 = secondString2.substring(0,teamLocal-1);
			team2="";
		} else {
			wrestler2 = secondString2.substring(0,teamLocal-1);
			wrestler2=wrestler2.trim();
			team2 = secondString2.substring(teamLocal+1,secondString2.length()-1);
			team2=team2.trim();
		}
        if ( result.equals("Fall)") ) {
        	System.out.println("here");
        }
		if ( result.equals(FORFEIT_TOKEN) ) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.FFT);
		} else if ( result.equals(M_FOR_TOKEN) ) {
			if ( res.length > 1 & res[1].equals(FORFEIT_TOKEN) ) {
				theBout.setMatchResultType(WrestlingLanguage.MatchResultType.FFT);
			}
		} else if ( result.equals(FALL_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.FALL) ;
		} else if ( result.equals(TECH_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.TECH);
		} else if ( result.equals(MD_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.MD) ;
		} else if ( result.equals(DEC_TOKEN)|| result.equals(SV_TOKEN) || result.equals(TB_TOKEN) || result.equals(UTB_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.DEC);
		} else if ( result.equals(DQ_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.DQ);
		} else if ( result.equals(INJ_TOKEN) || result.equals(DEF_TOKEN)) {
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.INJ);
		} else if ( result.equals(NC_TOKEN )) {	
			theBout.setMatchResultType(WrestlingLanguage.MatchResultType.NC);
		} else {
			throw new ExcelExtractorException( "Unknown match result type encountered... <" + result + ">" ,rowNumAt);
		}
		
		if ( team1.equals(team)|| ignoreTeams ) {
			theBout.setMainName(wrestler1);
			theBout.setMainTeam(team1);
			theBout.setWin();
			theBout.setOpponentName(wrestler2);
			theBout.setOpponentTeam(team2);
			
		} else if (team2.equals(team) ) {
			theBout.setMainName(wrestler2);
			theBout.setMainTeam(team2);
			theBout.setLoss();
			theBout.setOpponentName(wrestler1);
			theBout.setOpponentTeam(team1);
		} else if ( ! ignoreTeams ){
			throw new ExcelExtractorException("ERROR " + team + " not equal to " + team1 + " or " + team2,rowNumAt);
		}	
		
		return theBout;
		
	}
	private DualMeet initializeDual(String eventString) throws ExcelExtractorException {
		String[] tokens = eventString.split(" vs. ");
		if (tokens.length != 2 ) {
			throw new ExcelExtractorException ("error in initializeDualString with " + eventString + " length is " + tokens.length,rowNumAt);
		}
		DualMeet theDual = new DualMeet();
		theDual.setMainTeam(team);
		int lastParen = tokens[1].lastIndexOf('(');
		String team1 = tokens[0];
		String team2 = tokens[1].substring(0,lastParen -1);
		String dt = tokens[1].substring(lastParen+1,tokens[1].length()-1);
		if ( team1.equals(team) ) { 
			theDual.setOpponent(team2);
		} else {
			theDual.setOpponent(team1);
		}
		theDual.setEventDate(dt);
		theDual.setEventTitle(team2 + " Dual");
		
		return theDual;
	}
	private Tournament initializeTourney(String eventString) throws ExcelExtractorException {
		
		Tournament theTourney = new Tournament();
		theTourney.setMainTeam(team);
		theTourney.setEventTitle(eventString);
		return theTourney;
	}
		
	private boolean isATourney(String eventString) {
	  /*
	   * For now, if it is not a dual, it must be a tourney.
	   */
	   if ( isADual(eventString) ) {
		   return false;
	   }
	   return true;
	}
	private boolean isATourneyPAW(String eventString) {
		   if ( eventString.contains(DISTRICTS_TOKEN_PAW) || eventString.contains(REGIONS_TOKEN_PAW) || eventString.contains(STATES_TOKEN_PAW)  ) {
			   return true;
		   }
		   if ( eventString.contains("Tournament")) { return true; }
		   return false;
	}
	private boolean isATeamNameHeader(String eventString) {
		   if ( eventString.contains("SeedingTeam") ) {
			   return true;
		   }
		   return false;
	}
	private boolean isAWeightInteger(String s) {
		try { 
			int i = Integer.parseInt(s);
			if ( i > 100 && i < 300 ) {
				return true;
			}
		} catch ( Exception e ) {
			return false;
		}
		return false;
	}
	private boolean isABoutRowPAW(String eventString) {
		String [] tokens = eventString.split(" - ");
		if ( tokens.length > 1  && this.isAWeightInteger(tokens[0])) {
			System.out.println("tokens[0]->" + tokens[0] + "<");
			return true;
		}
		return false;
	}
	private boolean isATourneyRoundHeaderPAW(String eventString) {
		if ( eventString.equals(PAHSGoogleSheetsExtractor.PRELIMINARIES_PAW ) ) {
			return true;
		} else if ( eventString.equals(PAHSGoogleSheetsExtractor.CHAMPIONSHIP_R1_PAW) ) {
			return true;
		} else if ( eventString.equals(PAHSGoogleSheetsExtractor.PIGTAILS_PAW) ) {
			return true;
		} else if ( eventString.equals(PAHSGoogleSheetsExtractor.CHAMPIONSHIP_R2_PAW) ) {
			return true;
	 	} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.CHAMPIONSHIP_R3_PAW ) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.CHAMPIONSHIP_R4_PAW ) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.CHAMPIONSHIP_QTRS_PAW) ) {
			return true; 
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.CHAMPIONSHIP_SEMI_PAW) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.FIFTH_PAW) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.SEVENTH_PAW) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.THIRD_PAW) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.CHAMPIONSHIP_FINALS_PAW ) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.CONSOLATION_R1_PAW ) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.CONSOLATION_R2_PAW ) ) {
			return true;
		} else if ( eventString.equals(	 PAHSGoogleSheetsExtractor.CONSOLATION_R3_PAW ) ) {
			return true;
		} else if ( eventString.equals( PAHSGoogleSheetsExtractor.CONSOLATION_R4_PAW ) ) {
			return true;
		} else if ( eventString.equals( PAHSGoogleSheetsExtractor.CONSOLATION_SEMIS_PAW ) ) {
			return true;
		}
		return false;
	}
	private boolean isMatchHeaderToken(List<Object> thisRow ) {
		if ( thisRow.size() >= 1 ) {
			String token = thisRow.get(0).toString();
			if ( token.equals(MATCHES_TOKEN) || 
				token.equals(DASHBOARD_TOKEN) || 
				token.equals(TIE_BREAKING_TOKEN) || 
				token.equals(SUMMARY_TOKEN) || 
				token.equals(DUALS_TOKEN) || 
				token.equals(MORE_TOKEN) || 
				token.equals(WEIGHTS_TOKEN) ) {
				verboseMessage("Token is match header " + token); 
				return true;
			}
		}
		verboseMessage("Token is not a match header "); 
		return false;
	}
	private void processDualHeaderRows(List<List<Object>> resultSheet) throws Exception {
		String checkCell;
		boolean stillProcessing = true;
		while ( stillProcessing ) {
			System.out.println("processing->" + rowNumAt);
			
			List<Object> nextRow = resultSheet.get(rowNumAt);
			if (nextRow.size()==0) {
				verboseMessage("empty row");
				rowNumAt++;
			} else {
				checkCell = nextRow.get(0).toString();
				if ( isABlankRow(nextRow)) {
					verboseMessage("skipping blank row");
					rowNumAt++;
				} else {
					if ( checkCell != null && checkCell.length() > 0 ) {
						if ( checkCell.equals(MATCHES_TOKEN) ||
							checkCell.equals(DASHBOARD_TOKEN) ||
							checkCell.equals(TIE_BREAKING_TOKEN) ||
							checkCell.equals(SUMMARY_TOKEN) ||
							checkCell.equals(WEIGHTS_TOKEN) ||
							checkCell.equals(DUALS_TOKEN) ||
							checkCell.equals(MORE_TOKEN) ) {
							verboseMessage("At Dual header record" ) ;
							rowNumAt++;
						}
					} else {
						String wCell = nextRow.get(1).toString();
						if (wCell != null ) {
							if (wCell.equals(WEIGHT_TOKEN) ) {
								verboseMessage("Past Dual Headers");
								stillProcessing = false;
								rowNumAt--;
							}
						} else {
							throw new ExcelExtractorException("Unknown Dual Header",rowNumAt);	
						}
					}
				}
				
			}
		   
	   }
	 
	   /* Now should find dual header row. */
	   rowNumAt++;
	   List<Object> dualHeaderRow = resultSheet.get(rowNumAt);
	   if ( dualHeaderRow == null ) {
		   throw new ExcelExtractorException("empty row when expected dual header row at " + rowNumAt,rowNumAt);
	   }
	   int lastCellNum = dualHeaderRow.size()-1;
	   if ( lastCellNum != 4 ) {
		   throw new ExcelExtractorException ("Unexpected Header Count of " + lastCellNum + " at " + rowNumAt,rowNumAt);
	   }
	   
	   verboseMessage("Processed Dual Meet Headers Successfully.");
	   return;
  }	
	private int processTourneyHeaderRows(List<List<Object>> resultSheet) throws ExcelExtractorException {
       int rowCheck=1;
	   String checkCell;
	   List<Object> teamsRow = resultSheet.get(rowNumAt+rowCheck);
	   if (teamsRow == null) {
		   throw new ExcelExtractorException("Didn't find Teams record. ",rowNumAt);
	   }
	   checkCell = teamsRow.get(0).toString();
	   if ( checkCell == null ) {
		   throw new ExcelExtractorException ("Teams row was empty. ",rowNumAt);
	   }
	   if (! checkCell.equals(TEAMS_TOKEN) ) {
		   throw new ExcelExtractorException( "Unexpedcted non Teams record found.  " + checkCell, rowNumAt );
       }
	   rowCheck++;
       List<Object> divisionsRow = resultSheet.get(rowNumAt+rowCheck);
	   if (divisionsRow == null) {
		   throw new ExcelExtractorException("Didn't find Divisions record. ",rowNumAt);
	   }
	   checkCell = divisionsRow.get(0).toString();
	   if ( checkCell == null ) {
		   throw new ExcelExtractorException ("Divisions row was empty. ",rowNumAt);
	   }
	   if (!checkCell.equals(DIVISIONS_TOKEN) ) {
		   throw new ExcelExtractorException( "Unexpedcted Tourney record found.  " + checkCell,rowNumAt );
       }
	   rowCheck++;
       List<Object> weightsRow = resultSheet.get(rowNumAt+rowCheck);
	   if (weightsRow == null) {
		   throw new ExcelExtractorException("Didn't find Weights record. ",rowNumAt);
	   }
	   checkCell = weightsRow.get(0).toString();
	   if ( checkCell == null ) {
		   throw new ExcelExtractorException ("Weights row was empty. ",rowNumAt);
	   }
	   if (!checkCell.equals(WEIGHTS_TOKEN) ) {
		   throw new ExcelExtractorException( "Unexpedcted Weights record found.  " + checkCell,rowNumAt );
       }
	   rowCheck++;
       List<Object> wrestlersRow = resultSheet.get(rowNumAt+rowCheck);
	   if (wrestlersRow == null) {
		   throw new ExcelExtractorException("Didn't find Wrestlers record. ",rowNumAt);
	   }
	   checkCell = wrestlersRow.get(0).toString();
	   if ( checkCell == null ) {
		   throw new ExcelExtractorException ("Wrestlers row was empty. ",rowNumAt);
	   }
	   if (!checkCell.equals(WRESTLERS_TOKEN) ) {
		   throw new ExcelExtractorException( "Unexpedcted Dual record found.  " + checkCell,rowNumAt );
       }
	   rowCheck++;
       List<Object> moreRow = resultSheet.get(rowNumAt+rowCheck);
	   if (moreRow == null) {
		   throw new ExcelExtractorException("Didn't find More record. ",rowNumAt);
	   }
	   checkCell = moreRow.get(0).toString();
	   if ( checkCell == null ) {
		   throw new ExcelExtractorException ("More row was empty. ",rowNumAt);
	   }
	   if (!checkCell.equals(MORE_TOKEN) ) {
		   throw new ExcelExtractorException( "Unexpedcted Dual record found.  " + checkCell,rowNumAt );
       }
	   /* Should find a blank row next. */
	   rowCheck++;
	   List<Object> blankRow = resultSheet.get(rowNumAt+rowCheck);

	   if ( ! isABlankRow(blankRow) ) {
		   checkCell = blankRow.get(0).toString();
		   if ( checkCell.substring(0,5).equals("Team:") ) {
			  rowCheck++;
			  blankRow = resultSheet.get(rowNumAt+rowCheck);
			  if ( !isABlankRow(blankRow)) {
				  throw new ExcelExtractorException ("expecting blank row  or Team: at " + (rowNumAt+rowCheck),rowNumAt);
			  }
		   } else { 
			   throw new ExcelExtractorException ("expecting blank row  or Team: at " + (rowNumAt+rowCheck),rowNumAt);
		   }
	   }
	   /* Now should find tourney header row. */
	   rowCheck++;
	   List<Object> tourneyHeaderRow = resultSheet.get(rowNumAt+rowCheck);
	   if ( tourneyHeaderRow == null ) {
		   throw new ExcelExtractorException("empty row when expected tourney header row at " + (rowNumAt+rowCheck),rowNumAt);
	   }
	   int lastCellNum = tourneyHeaderRow.size();
	   if ( lastCellNum < 5 ) {
		   throw new ExcelExtractorException ("Unexpected Header Count of " + lastCellNum + " at " + (rowNumAt+rowCheck),rowNumAt);
	   }
	   
	   verboseMessage("Processed Tourney Headers Successfully."); 
	   return rowCheck;
  }	
	private int processDualMatches(DualMeet d, List<List<Object>> resultSheet) throws ExcelExtractorException {
       int rowCheck=1;
	   /*
	    *   Should find 14 weights in a dual.  
		*/
       // NEED TO FIX WEIGHT CLASS NUMBERS
	   for ( int i=0; i<DualMeet.getHSWeightList().length; i++ ) {
			List<Object> aRow = resultSheet.get(rowNumAt+rowCheck);
			String weightCell = aRow.get(1).toString();
			String matchCell = aRow.get(2).toString();
			Bout b = extractDualMatch(matchCell,weightCell);
			if ( b == null ) {
				verboseMessage("Processed non match row..." );
			} else {
				b.setMatchDate(d.getEventDate());
				if ( b.getOpponentTeam() == null || b.getOpponentTeam().length() == 0 ) {
					b.setOpponentTeam(d.getOpponent());
				}
				d.addBout(b);	
				b.setEvent(d);
				verboseMessage("Processed...." + b ); 
			}
			rowCheck++;
	   }
       if ( d.isFullDual() ) {
 	       verboseMessage("Processed Dual Meet  Successfully."); 
	   } else {
		   verboseMessage("This is not a full dual meet." ) ; 
       }
	   return rowCheck;
    }	
	private int processTourneyMatches(Tournament t, List<List<Object>> resultSheet) throws ExcelExtractorException {
		return processTourneyMatchesOverride(t,resultSheet,false);
	}
	private int processTourneyMatchesOverride(Tournament t, List<List<Object>> resultSheet, Boolean ignoreTeams) throws ExcelExtractorException {
	
       int rowCheck=1;
	   /*
	    *   Process until a blank row.  
		*/
		boolean atBlankRow = false;
		
	   while ( ! atBlankRow && rowNumAt+rowCheck < resultSheet.size()) {
		   List<Object> aRow = resultSheet.get(rowNumAt+rowCheck);
		   if ( aRow == null || aRow.size()==0 ) {
			   atBlankRow = true;
			   rowCheck--;
		   } else if ( aRow.size() == 1 ) {
			   atBlankRow = true;
			   rowCheck--; 
		   } else {
				String weightCell = aRow.get(1).toString();
				String matchCell = aRow.get(2).toString();
				
				System.out.println("---->"  + weightCell + " -->" + matchCell);
				Bout b = extractTourneyMatchOverride(matchCell,weightCell,ignoreTeams);
				/* if the bout returned is null that means it was a bye round and we skip it. */
				if ( b != null ) {   
			     b.setMatchDate(t.getEventDate());
				 t.addBout(b);
				 b.setEvent(t);
			     verboseMessage("Processed...." + b );
				}
				rowCheck++;
			}
	   }

	   verboseMessage("Processed Tourney  Successfully.");
	   return rowCheck;
    }	
    private void verboseMessage(String message) {
		if ( verbose ) {
			System.out.println("ROWAT<" + (rowNumAt+1) + ">-" + message);
		}
	}
	private Team extractRoster(Team t) throws Exception {

		rowNumAt=0;
		
		String range = SHEET_ROSTER + "!A:G";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
	    verboseMessage("Roster: " + values.size());;
		/*
		 * This will read in an initialize the team roster.
		 * 
		 */
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("ROSTER: PROCESSING ROW " + rowNumAt + "..." );
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt ==  null ) {
				/* Skip null rows */
				verboseMessage("ROSTER: null row. ");  
			} else {
				verboseMessage("ROSTER: ROW<" + rowNumAt + "> Cells<" + rowAt.size() + ">");
				if ( rowAt.size() >= 7 ) {
					String nameCell = rowAt.get(1).toString();
					if ( nameCell.equals(ROSTER_NAME_TOKEN) ) {
						verboseMessage("ROSTER: at header row.");
					} else {
					
						String wtClassVal = rowAt.get(3).toString();
						String genderVal = rowAt.get(4).toString();
						String gradeVal = rowAt.get(5).toString();
						String recordVal = rowAt.get(6).toString();
						verboseMessage( nameCell + wtClassVal + genderVal + gradeVal + recordVal );
						if ( t.wrestlerExists(nameCell) ) {
							throw new ExcelExtractorException("LAST YEAR ROSTER: wrestler " + nameCell + " exists already.",rowNumAt);
						} else {
							Wrestler aWrestler = new Wrestler(nameCell,team);
							aWrestler.setTrackWtClass(wtClassVal);
							aWrestler.setGender(getGender(genderVal));
							aWrestler.setGrade(getGrade(gradeVal));
							aWrestler.setTrackRecord(recordVal);
							t.addWrestler(aWrestler);
							aWrestler.printVerbose();
						}
					}
				} else {
					verboseMessage("ROSTER: Skipping Row...");
				}
			} 
			rowNumAt++;
		}
		return t;
	}
	private Team extractWeighInHistory(Team t) throws Exception {
		rowNumAt=0;
		
		String range = SHEET_WEIGHIN_HISTORY + "!A:E";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null || values.size() == 0 ) {
			return t;
		}

		verboseMessage("Weigh In History: rows->" + values.size());
		/*
		 * This will read in and Build a history then add it to a wrestler.
		 */
		
		
		Wrestler wrestlerAt;
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("WeighInHistory: PROCESSING ROWS ...");
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt ==  null ) {
				/* Skip null rows */
				verboseMessage("WeighInHistory: null row. ");  
			} else {
				verboseMessage("WeighInHistory: Cells<" + rowAt.size() + ">");
				String header = rowAt.get(0).toString();
			
				verboseMessage("Wrestler " + header );
				int io = header.indexOf(WEIGHIN_TOKEN);
				String wrestlerName = header.substring(0,header.indexOf(WEIGHIN_TOKEN)-1);
				wrestlerAt=t.getWrestler(wrestlerName);
				WeighInHistory wiHistory = new WeighInHistory();
				wiHistory.setName(wrestlerName);
				if ( wrestlerAt == null ) {
					throw new ExcelExtractorException("Can not find wrestler " + wrestlerName, rowNumAt );
				}
				verboseMessage("WeighInHistory: <" + header + ">");
				rowNumAt++;
				boolean pHeaders = true;
				while ( pHeaders ) {
					rowAt=values.get(rowNumAt);
					if ( rowAt.size() <= 1 ) {
						rowNumAt++;
					} else {
						String firstVal = rowAt.get(0).toString();
						String secondVal = rowAt.get(1).toString();
						if ( firstVal != null && firstVal.length() > 0 ) {
							/* still at headers */
							rowNumAt++;
						} else if ( secondVal != null && secondVal.length() > 0 ) {
							/* now on a wi row. */
							pHeaders = false;
						} else if ( isABlankRow(rowAt) ) {
							verboseMessage("Skipping Blank Row");
							rowNumAt++;
						} else {
							throw new ExcelExtractorException("WeighInHistory: At exception row. ", rowNumAt );
						}
					}
				}
				verboseMessage("WeighInHistory: Finished Header rows. ");
				/* processing weigh in records header now */
				String dt = rowAt.get(1).toString();
				if ( dt == null ) { 
					throw new ExcelExtractorException("Unexpected empty cell at row <",rowNumAt);
				}
				if ( ! dt.equals(DATE_TOKEN) ) {
					throw new ExcelExtractorException("Unexpected token <" + dt + ">", rowNumAt);
				}
				rowNumAt++;
				boolean pRow = true;
				while ( pRow && rowNumAt < values.size()) {
					rowAt=values.get(rowNumAt);
					System.out.println("got->" + rowNumAt + " size->" + rowAt.size());
					if (  isABlankRow(rowAt) ) {
						/* skip blank row. */
						verboseMessage("skip blank row");
						rowNumAt++;
					} else {
						String ckCell = rowAt.get(0).toString();
						if ( ckCell == null || ckCell.length() == 0 ) {
							WeighIn wi = new WeighIn();
							wi.setWIDate(rowAt.get(1).toString());
							wi.setWIEvent(rowAt.get(2).toString());
							
							String wiString = DNP_TOKEN;
							if ( rowAt.size() > 3 ) {
								wiString = rowAt.get(3).toString();
							}
							if ( wiString != null ) {
								if ( wiString.equals(DNP_TOKEN) ) {
									wi.setWIWeight(0);
								} else {
									Float wt = Float.valueOf(wiString);
									wi.setWIWeight(wt);
								}
								if ( rowAt.size() > 4 ) {
									String ss = rowAt.get(4).toString();
									if ( ss != null ) {
										wi.setEntryDateTime(ss);
									}
								}
								wiHistory.addWI(wi);
							}
							rowNumAt++;
						} else {
							System.out.println("ckCell = " + ckCell );
							pRow = false;
							rowNumAt--;
						}
					}
					
				}
				wrestlerAt.setWeighInHistory(wiHistory);
			} 
			rowNumAt++;
		}
		return t;
	}
	private WrestlingLanguage.Gender getGender(String g )  throws ExcelExtractorException {
		if ( g.equals( GENDER_M_TOKEN ) ) {
			return WrestlingLanguage.Gender.M;
		} else if ( g.equals( GENDER_F_TOKEN ) ) {
			return WrestlingLanguage.Gender.F;
		} else {
			throw new ExcelExtractorException("Unknown Gender <" + g + "> found." ,rowNumAt);
		}
	}
    private WrestlingLanguage.Grade getGrade(String gs ) throws ExcelExtractorException {
		if ( gs.equals ( GRADE_FR_TOKEN ) ) {
			return WrestlingLanguage.Grade.FR;
		} else if ( gs.equals ( GRADE_SO_TOKEN ) ) {
			return WrestlingLanguage.Grade.SO;
	    } else if ( gs.equals ( GRADE_JR_TOKEN ) ) {
			return WrestlingLanguage.Grade.JR;
		} else if ( gs.equals ( GRADE_SR_TOKEN ) ) {
			return WrestlingLanguage.Grade.SR; 
		} else {
			throw new ExcelExtractorException( "Unknown Grade Token found <" + gs + ">", rowNumAt);
		}
	}
	private Team extractLastYearRoster(Team t) throws Exception {
		
		rowNumAt=0;
		
		String range = SHEET_LASTYEAR_ROSTER + "!A:G";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
	    verboseMessage("Last Year Roster: " + values.size());;
		/*
		 * This will read in an initialize the team roster.
		 * 
		 */
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("LAST YEAR ROSTER: PROCESSING ROW " + rowNumAt + "..." );
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt ==  null ) {
				/* Skip null rows */
				verboseMessage("LAST YEAR ROSTER: null row. ");  
			} else {
				verboseMessage("LAST YEAR ROSTER: ROW<" + rowNumAt + "> Cells<" + rowAt.size() + ">");
				if ( rowAt.size() >= 7 ) {
					String nameCell = rowAt.get(1).toString();
					if ( nameCell.equals(ROSTER_NAME_TOKEN) ) {
						verboseMessage("LAST YEAR ROSTER: at header row.");
					} else {
					
						String wtClassVal = rowAt.get(3).toString();
						String genderVal = rowAt.get(4).toString();
						String gradeVal = rowAt.get(5).toString();
						String recordVal = rowAt.get(6).toString();
						verboseMessage( nameCell + wtClassVal + genderVal + gradeVal + recordVal );
						if ( t.wrestlerLastYearExists(nameCell) ) {
							throw new ExcelExtractorException("LAST YEAR ROSTER: wrestler " + nameCell + " exists already.",rowNumAt);
						} else {
							Wrestler aWrestler = new Wrestler(nameCell,team);
							aWrestler.setTrackWtClass(wtClassVal);
							aWrestler.setGender(getGender(genderVal));
							aWrestler.setGrade(getGrade(gradeVal));
							aWrestler.setTrackRecord(recordVal);
							t.addLastYearWrestler(aWrestler);
							aWrestler.printVerbose();
						}
					}
				} else {
					verboseMessage("LAST YEAR ROSTER: Skipping Row...");
				}
			} 
			rowNumAt++;
		}
		return t;
	}
	/*
	 *  This is reading a roster from PA-Wrestling.com
	 */
	private Team extractLastYearRosterPAW(Team t) throws Exception {
		
		rowNumAt=0;
		
		String range = SHEET_LASTYEAR_ROSTER_PAW + "!A:K";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
	    verboseMessage("Last Year Roster: " + values.size());;
		/*
		 * This will read in an initialize the team roster.
		 * 
		 */
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("LAST YEAR ROSTER: PROCESSING ROW " + rowNumAt + "..." );
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt ==  null ) {
				/* Skip null rows */
				verboseMessage("LAST YEAR ROSTER: null row. ");  
			} else {
				verboseMessage("LAST YEAR ROSTER: ROW<" + rowNumAt + "> Cells<" + rowAt.size() + ">");
				if ( rowAt.size() >= 11 ) {
					String nameCell = rowAt.get(1).toString();
					String tokens[]={"",""};
					String recordWinVal="";
					String recordLossVal="";
					if ( nameCell.equals(ROSTER_NAME_TOKEN) || nameCell.equals("") ) {
						verboseMessage("LAST YEAR ROSTER: at header row.");
					} else {
						try {
							tokens = nameCell.split(", ");
						
							recordWinVal = rowAt.get(2).toString();
							recordLossVal = rowAt.get(3).toString();
	
							verboseMessage( tokens[1] + tokens[0] + recordWinVal + recordLossVal );
						} catch (Exception e ) { 
							System.out.println("Error splitting->" + nameCell);
							e.printStackTrace();
						}
						Wrestler aWrestler = t.getLastYearWrestler(tokens[1] + " " + tokens[0]);
						if ( aWrestler == null ) {
							verboseMessage("LAST YEAR ROSTER: wrestler " + nameCell + " does not exist." );
						} else {
							aWrestler.setTrackLastYearRecord( recordWinVal + "W-" + recordLossVal + "L" );
							//t.addLastYearWrestler(aWrestler);
							aWrestler.printVerbose();
						}

					}
				} else {
					verboseMessage("LAST YEAR ROSTER: Skipping Row...");
				}
			} 
			rowNumAt++;
		}
		return t;
	}
	private boolean firstColOnlyContent(List<Object> r) {
		if ( r.size() == 1) { return true; }

		return false;
	}
	/*
	 * This is used to skip rows at the footer of a dual that are probably
	 * points for misconduct. 
	 */
	private boolean garbageRecord(List<Object> r) {

		String matchCell = r.get(2).toString();
		if ( matchCell != null ) {
			if ( matchCell.length() == 0 ) {
				return true;
			}
		} else {
			return true;
		}
		return false;
	}	
		
	private boolean isABlankRow(List<Object> r) {
		if ( r == null ) { return true; }
		if ( r.size() == 0 ) { return true; }
		if ( r.size() == 1 && r.get(0).toString().length() == 0 ) { return true; }
		return false;
	}
    public Team extractResults(Team theTeam) throws Exception {
		/*
		 * This is the processing of the sheet that has dual and tourney results for a team on it.
		 */		   
		rowNumAt=0;
		
		String range = SHEET_RESULTS + "!A:E";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null || values.size() == 0 ) {
			return theTeam;
		}

		/*
		 * This while loop will process chunks of the results.  This is why the rowAt is not incremented
		 * in the main line of a for loop.
		 */
		boolean inAnEventFlag = false;   /* this flag tells me if we are processing an event */
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("PROCESSING ROW ...");
			  
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt.size() == 0 ) {
				/* Skip empty rows */
				verboseMessage(" empty row. ");
				rowNumAt++;
			} else {
				/* Check and See if we are at a new event. */
				if ( inAnEventFlag == false ) {
                    verboseMessage("InAnEventFlag is false"); 
					if ( ! firstColOnlyContent(rowAt) ) {
						if ( garbageRecord(rowAt) ) {
							verboseMessage("Skipping a garbage record");
						} else {
							throw new ExcelExtractorException("Something weird PhysicalNumberOfCells is <" + rowAt.size() + "> expecting 0->" + rowAt + "<" ,rowNumAt);
						}	
					} else {
						String cellZero = rowAt.get(0).toString();
						if ( isMatchHeaderToken(rowAt) ) {
							throw new ExcelExtractorException("Something weird",rowNumAt);
						} else if ( cellZero.startsWith(OFFICIAL_TOKEN) ) {
							verboseMessage("Skip row, it is a lingering Official row from dual.");
						} else if ( cellZero.startsWith(WINNING_TEAM_TOKEN) ) {
							verboseMessage("Skip row, winning team footer.");
						} else if ( cellZero.startsWith(CLICK_HERE_TOKEN) ) {
							verboseMessage("Skip row, click here row found.");
						} else {
						  /* 
						   * We are at a new event.  Next step is to see if it is a tournament or a dual.
						   */
						  String eventString = cellZero;
					      verboseMessage(" is a match <" + eventString + ">");
						  inAnEventFlag = true;
						  /*
						   *  Check to see if it is a dual
						   */
						   if ( this.isADual(eventString) ) {
							   verboseMessage(" and dual confirmed. ");
							   DualMeet d = this.initializeDual(eventString);
							   rowNumAt++;
							   /* This code makes sure the next 6 records are of dual format. 
							    * It will throw an exception if not.
								*/
							   this.processDualHeaderRows(values);
							   
							   verboseMessage("----- Dual:" + d );
							   /*
							    * Now we process the dual itself.
							    */
							   int addRow = this.processDualMatches(d,values);
							   rowNumAt += addRow;
							   verboseMessage("rowNumAt now " + rowNumAt);
							   /* look for trailer record. */
							   rowAt = values.get(rowNumAt);
							   if (rowAt != null) {
								   String c = rowAt.get(0).toString();
								   if ( c.equals(DUAL_FOOTER_USP)) {
									  verboseMessage("At Unsportsmanlike point");
									  rowNumAt++;
									  rowAt=values.get(rowNumAt);
									  c = rowAt.get(0).toString();

								   }
								   if ( c.equals(DUAL_FOOTER_TOKEN) ) {
									   verboseMessage("At Dual Footer row " );
								   } else {
									   rowNumAt--;
								   }
							   }
							   theTeam.addDualMeet(d);
							   inAnEventFlag=false;
						   } 
						   /*
						    * If it is not a dual, check to see if it is a tournament.
						    */
						    else if ( isATourney(eventString) ) {
								Tournament t = initializeTourney(eventString);
								verboseMessage(" and a tourney confirmed. ");
								 /* This code makes sure the next 6 records are of dual format. 
							    * It will throw an exception if not.
								*/
							   int addRow = this.processTourneyHeaderRows(values);
							   rowNumAt += addRow; 
							   verboseMessage("----- Tourney:" + t);
							    /*
							    * Now we process the tourney itself.
							    */
							   addRow = this.processTourneyMatches(t,values);
							   rowNumAt += addRow;
							   verboseMessage("rowNumAt now " + rowNumAt);
							   theTeam.addTournament(t);
							   inAnEventFlag=false;
						    }
						   /* 
						    * Something went wrong, throw an exception....
							*/
							else {
								throw new ExcelExtractorException("Can't determine if dual or tourney. ",rowNumAt);
						    }
						}
					}	
					rowNumAt++;
				} else {   /*here we are already in an event */
					if ( isMatchHeaderToken(rowAt) ){
						verboseMessage(" is a match token") ;
					} else {
						verboseMessage(" is not a match token");
				    }
					rowNumAt++;
				}
			}
		}
		return theTeam;
	}
	private void setPrestige(Wrestler w, String tourney, String round, WrestlingLanguage.WinOrLose worl, int year ) throws ExcelExtractorException {

		WrestlingLanguage.Prestige pNow = null;
	
		if ( tourney.equals(DISTRICTS_TOKEN) || tourney.equals(DISTRICTS_TOKEN_D1_AA) || tourney.equals(DISTRICTS_TOKEN_D3_AAA_S3)|| tourney.equals(DISTRICTS_TOKEN_D1_AAA_SC) || tourney.equals(DISTRICTS_TOKEN_D1_AAA_SS)|| tourney.equals(DISTRICTS_TOKEN_D12_AAA)|| tourney.equals(DISTRICTS_TOKEN_D10_AA)|| tourney.equals(DISTRICTS_TOKEN_D3_AA)|| tourney.equals(DISTRICTS_TOKEN_D6_AA)|| tourney.equals(DISTRICTS_TOKEN_D1_AA_112)|| tourney.equals(DISTRICTS_TOKEN_D1_AAA_SW)|| tourney.equals(DISTRICTS_TOKEN_D7_AAA_SE)|| tourney.equals(DISTRICTS_TOKEN_D1_AAA_SE)|| tourney.equals(DISTRICTS_TOKEN_D1_AAA_SW)|| tourney.equals(DISTRICTS_TOKEN_D1_AA_SN)|| tourney.equals(DISTRICTS_TOKEN_D1_AAA_SN)|| tourney.equals(DISTRICTS_TOKEN_D2_AAA)|| tourney.equals(DISTRICTS_TOKEN_D2_AA)|| tourney.equals(DISTRICTS_TOKEN_D11_AAA) || tourney.equals(DISTRICTS_TOKEN_D11_AA) )  {			
			if ( round.equals(CH_R1_TOKEN) ||round.equals(CH_R1_2_TOKEN)  ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.DQuarters;
				} else {
					pNow = WrestlingLanguage.Prestige.DPrelim;
				}
					
			} else if ( round.equals(QRTRS_TOKEN) || round.equals(QRTRS2_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.D6th;
				} else {
					pNow = WrestlingLanguage.Prestige.DQuarters;
				}
			} else if ( round.equals(CH_PIGTAILS) || round.equals(CH_R2_TOKEN)|| round.equals(CH_R2_2_TOKEN) ) {	
				pNow = WrestlingLanguage.Prestige.DPrelim;
			} else if ( round.equals(SEMIS_TOKEN) || round.equals(SEMIS2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.D2nd;
				} else {
					pNow = WrestlingLanguage.Prestige.D6th;
				}
			} else if ( round.equals(FINALS_TOKEN) || round.equals(FINALS2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.D1st;
					w.setDistrictSeedingPrestige(WrestlingLanguage.Prestige.D1st);
				} else {
					pNow = WrestlingLanguage.Prestige.D2nd;
					w.setDistrictSeedingPrestige(WrestlingLanguage.Prestige.D2nd);

				}
			} else if ( round.equals(CONS_3_4_TOKEN) ||  round.equals(CONS_3_4_2_TOKEN)){
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.D3rd;
					w.setDistrictSeedingPrestige(WrestlingLanguage.Prestige.D3rd);

				} else {
					pNow = WrestlingLanguage.Prestige.D4th;
					w.setDistrictSeedingPrestige(WrestlingLanguage.Prestige.D4th);

				}
			// for now this is a hack. need to fix once pa prestige is understood.  
			} else if ( round.equals(CONS_5_6_TOKEN) || round.equals(CONS_5_6_2_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.D5th;
					w.setDistrictSeedingPrestige(WrestlingLanguage.Prestige.D5th);

				} else {
					pNow = WrestlingLanguage.Prestige.D6th;
					w.setDistrictSeedingPrestige(WrestlingLanguage.Prestige.D6th);

				}
			} else if ( round.equals(CONS_7_8_TOKEN) || round.equals(CONS_7_8_2_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.D7th;
				} else {
					pNow = WrestlingLanguage.Prestige.D8th;
				}
			} else if ( round.equals(CONS_R1_TOKEN)|| round.equals(CONS_R1_2_TOKEN) ){
				pNow = WrestlingLanguage.Prestige.DPrelim;
			} else if ( round.equals(CONS_R2_TOKEN) || round.equals(CONS_R2_2_TOKEN)) {
				pNow = WrestlingLanguage.Prestige.DPrelim;
			} else if ( round.equals(CONS_R3_TOKEN) || round.equals(CONS_R3_2_TOKEN) || round.equals(CONS_QUARTERS) ) {
				pNow = WrestlingLanguage.Prestige.DPrelim;
			} else if ( round.equals(CONS_R4_TOKEN) ) {
				pNow = WrestlingLanguage.Prestige.DPrelim;
			} else if ( round.equals(CONS_R5_TOKEN) ) {
				pNow = WrestlingLanguage.Prestige.DPrelim;
			} else if ( round.equals(CONS_SEMI_TOKEN) || round.equals(CONS_SEMI2_TOKEN) ){
				pNow = WrestlingLanguage.Prestige.DPrelim;
			} else {
				throw new ExcelExtractorException("Unexpected round token found <" + round + ">", rowNumAt);
			}
			
		} else if ( tourney.equals(REGIONS_TOKEN)  || tourney.equals(REGIONS_TOKEN_SC_AAA)|| tourney.equals(REGIONS_TOKEN_NW_AA)|| tourney.equals(REGIONS_TOKEN_SW_AA)|| tourney.equals(REGIONS_TOKEN_SW_AAA)|| tourney.equals(REGIONS_TOKEN_NE_AAA) || tourney.equals(REGIONS_TOKEN_NE_AA) || tourney.equals(REGIONS_TOKEN_SE_AA) || tourney.equals(REGIONS_TOKEN_SE_AAA)) {
			if ( round.equals(CH_R1_TOKEN)  ||round.equals(CH_R1_2_TOKEN)) {
				pNow = WrestlingLanguage.Prestige.RWB1;
			} else if ( round.equals(QRTRS_TOKEN) || round.equals(QRTRS2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.R6th;
				} else {
					pNow = WrestlingLanguage.Prestige.RWB1;
				}
			} else if ( round.equals(SEMIS_TOKEN) || round.equals(SEMIS2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB1;
				} else {
					pNow = WrestlingLanguage.Prestige.R4th;
				}
			} else if ( round.equals(FINALS_TOKEN) || round.equals(FINALS2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB1;
					w.setRegionSeedingPrestige(WrestlingLanguage.Prestige.R1st);

				} else {
					pNow = WrestlingLanguage.Prestige.SWB1;
					w.setRegionSeedingPrestige(WrestlingLanguage.Prestige.R2nd);

				}
			} else if ( round.equals(CONS_3_4_TOKEN)  ||  round.equals(CONS_3_4_2_TOKEN)){
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB1;
					w.setRegionSeedingPrestige(WrestlingLanguage.Prestige.R3rd);
				} else {
					pNow = WrestlingLanguage.Prestige.SWB1;
					w.setRegionSeedingPrestige(WrestlingLanguage.Prestige.R4th);

				}
			} else if ( round.equals(CONS_5_6_TOKEN) || round.equals(CONS_5_6_2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.R5th;
					w.setRegionSeedingPrestige(WrestlingLanguage.Prestige.R5th);

				} else {
					pNow = WrestlingLanguage.Prestige.R6th;
					w.setRegionSeedingPrestige(WrestlingLanguage.Prestige.R6th);

				}
			} else if ( round.equals(CONS_R1_TOKEN) || round.equals(CONS_R1_2_TOKEN)  ){
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.R6th;
				} else {
					pNow = WrestlingLanguage.Prestige.RWB1;
				}
			} else if ( round.equals(CH_R2_TOKEN) || round.equals(CH_R2_2_TOKEN)|| round.equals(CONS_QUARTERS) ) {
				pNow = WrestlingLanguage.Prestige.RWB1;
			} else if ( round.equals(CONS_7_8_TOKEN)|| round.equals(CONS_7_8_2_TOKEN)  ) {
				pNow = WrestlingLanguage.Prestige.RWB1;
			} else if ( round.equals(CONS_R2_TOKEN) || round.equals(CONS_R2_2_TOKEN) ) {
				pNow = WrestlingLanguage.Prestige.RWB1;
			} else if ( round.equals(CONS_R3_TOKEN)  || round.equals(CONS_R3_2_TOKEN)  ) {
				pNow = WrestlingLanguage.Prestige.RWB1;
			} else if ( round.equals(CONS_R4_TOKEN) ) {
				pNow = WrestlingLanguage.Prestige.RWB1;
			} else if ( round.equals(CONS_R5_TOKEN) ) {
				pNow = WrestlingLanguage.Prestige.RWB1;
			} else if ( round.equals(CONS_SEMI_TOKEN) || round.equals(CONS_SEMI2_TOKEN)){
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB1;
				} else {
					pNow = WrestlingLanguage.Prestige.R6th;
				}
			} else {
				throw new ExcelExtractorException("Unexpected round token found <" + round + ">", rowNumAt);
			}

		} else if ( tourney.equals(STATES_TOKEN) || tourney.equals(STATES_TOKEN_PIAA_AAA) || tourney.equals(STATES_TOKEN_PIAA_AA) ) {
			if ( round.equals(CH_R1_TOKEN) ||round.equals(CH_R1_2_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB2;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB1;
				}
			} else if ( round.equals(PRELIMS_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB2;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB1;
				}
			} else if ( round.equals(CH_R2_TOKEN)  || round.equals(CH_R2_2_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB3;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB2;
				}
			} else if ( round.equals(QRTRS_TOKEN) || round.equals(QRTRS2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.S6th;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB3;
				}
			} else if ( round.equals(SEMIS_TOKEN) || round.equals(SEMIS2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.S2nd;
				} else {
					pNow = WrestlingLanguage.Prestige.S6th;
				}
			} else if ( round.equals(FINALS_TOKEN) || round.equals(FINALS2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.S1st;
					w.setStateSeedingPrestige(WrestlingLanguage.Prestige.S1st);
				} else {
					pNow = WrestlingLanguage.Prestige.S2nd;
					w.setStateSeedingPrestige(WrestlingLanguage.Prestige.S2nd);
				}
			} else if ( round.equals(CONS_3_4_TOKEN)  ||  round.equals(CONS_3_4_2_TOKEN)){
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.S3rd;
					w.setStateSeedingPrestige(WrestlingLanguage.Prestige.S3rd);
				} else {
					pNow = WrestlingLanguage.Prestige.S4th;
					w.setStateSeedingPrestige(WrestlingLanguage.Prestige.S4th);

				}
			} else if ( round.equals(CONS_5_6_TOKEN)|| round.equals(CONS_5_6_2_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.S5th;
					w.setStateSeedingPrestige(WrestlingLanguage.Prestige.S5th);

				} else {
					pNow = WrestlingLanguage.Prestige.S6th;
					w.setStateSeedingPrestige(WrestlingLanguage.Prestige.S6th);

				}
			} else if ( round.equals(CONS_7_8_TOKEN) || round.equals(CONS_7_8_2_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.S7th;
					w.setStateSeedingPrestige(WrestlingLanguage.Prestige.S7th);

				} else {
					pNow = WrestlingLanguage.Prestige.S8th;
					w.setStateSeedingPrestige(WrestlingLanguage.Prestige.S8th);
				}
			} else if ( round.equals(CONS_R1_TOKEN) || round.equals(CONS_R1_2_TOKEN)){
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB2;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB1;
				}
			} else if ( round.equals(CONS_R2_TOKEN)  || round.equals(CONS_R2_2_TOKEN)) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB3;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB2;
				}
			} else if ( round.equals(CONS_R3_TOKEN)  || round.equals(CONS_R3_2_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB3;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB3;
				}
			} else if ( round.equals(CONS_R4_TOKEN) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.SWB3;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB3;
				}
			} else if ( round.equals(CONS_R5_TOKEN)|| round.equals(CONS_QUARTERS) ) {
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.S8th;
				} else {
					pNow = WrestlingLanguage.Prestige.SWB3;
				}
			} else if ( round.equals(CONS_SEMI_TOKEN) || round.equals(CONS_SEMI2_TOKEN) ){
				if ( worl == WrestlingLanguage.WinOrLose.WIN ) {
					pNow = WrestlingLanguage.Prestige.S4th;
				} else {
					pNow = WrestlingLanguage.Prestige.S6th;
				}
			} else {
				throw new ExcelExtractorException("Unexpected round token found <" + round + ">", rowNumAt);
			}

		} else {
			throw new ExcelExtractorException("Unexpected Prestige tourney found <" + tourney, rowNumAt);

		}
		if ( pNow != null  ) {
			if ( year == 1 ) {
				if ( w.getPrestigeLastYear() == null  ) {
					w.setPrestigeLastYear(pNow);
				} else {
					if ( pNow.ordinal() > w.getPrestigeLastYear().ordinal() ) {
						w.setPrestigeLastYear(pNow);
					}
				}
			} else if ( year == 2 ) {
				if ( w.getPrestige2YearsAgo() == null  ) {
					w.setPrestige2YearsAgo(pNow);
				} else {
					if ( pNow.ordinal() > w.getPrestige2YearsAgo().ordinal() ) {
						w.setPrestige2YearsAgo(pNow);
					}
				}
			} else if ( year == 3 ) {
				if ( w.getPrestige3YearsAgo() == null  ) {
					w.setPrestige3YearsAgo(pNow);
				} else {
					if ( pNow.ordinal() > w.getPrestige3YearsAgo().ordinal() ) {
						w.setPrestige3YearsAgo(pNow);
					}
				}
			} else {
				throw new ExcelExtractorException("Unexpected Year passed " + year, rowNumAt);
			}
		}

	}
	private void syncPrestige(Team theTeam, int year) throws ExcelExtractorException {
	
		
		List<Tournament> lyt;
		if ( year == 1 ) {
			lyt = theTeam.getPrestigeLastYear();
		} else if ( year == 2 ) {
			lyt = theTeam.getPrestige2YearsAgo();
		} else if ( year == 3 ) {
			lyt = theTeam.getPrestige3YearsAgo();			
		} else {
			throw new ExcelExtractorException("Unexpected year " + year, rowNumAt);
		}
		
		for ( int i=0; i < lyt.size(); i++ ) {
			Tournament t = lyt.get(i);
			List<Bout> theBouts = t.getBouts();
			for ( int ii=0; ii < theBouts.size(); ii++ ) {
				String round = theBouts.get(ii).getRound();
				String name = theBouts.get(ii).getMainName();
				String tourney = "";
				if ( t.getEventTitle().contains(DISTRICTS_TOKEN) ) {
					tourney=DISTRICTS_TOKEN;
				} else if ( t.getEventTitle().contains(REGIONS_TOKEN) ) {
					tourney=REGIONS_TOKEN;
				} else if ( t.getEventTitle().contains(STATES_TOKEN) ) {
					tourney=STATES_TOKEN;
				} else {
					throw new ExcelExtractorException("Unexexpected Event string <" + t.getEventTitle(), rowNumAt);
				}
				Wrestler w = theTeam.getWrestler(name);
				if ( w != null ) {
					setPrestige(w,tourney,round,theBouts.get(ii).getWinOrLose(),year);
				}
			}
		}
		return;
	}
	public Team extractPrestige(Team theTeam,int year) throws Exception {
		/*
		 * This is the processing of last year's prestige sheet.
		 */	
		rowNumAt=0;
		String range="";
		if ( year == 1 ) {
		  range = SHEET_PRESTIGE_LAST_YEAR + "!A:E";
		} else if ( year == 2) {
			range = SHEET_PRESTIGE_2_YEAR + "!A:E";
		} else if ( year == 3) {
			range = SHEET_PRESTIGE_3_YEAR + "!A:E";
		} else { 
			throw new ExcelExtractorException("Prestige Year unknown <" + year + "> expecting 1,2 or 3",rowNumAt);

		}
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null  || values.size() == 0 ) {
			return theTeam;
		}
//////////
		System.out.println("PROCESSING PAW FILE");
		boolean inAnEventFlag = false;   /* this flag tells me if we are processing an event */
		String roundAt="";
		Tournament t=null;
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("PROCESSING ROW ...");
			  
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt.size() == 0 ) {
				/* Skip empty rows */
				verboseMessage(" empty row. ");
				rowNumAt++;
			} else {
				/* Check and See if we are at a new event. */
				 String cellZero = rowAt.get(0).toString();
				if ( inAnEventFlag == false ) {
                    verboseMessage("InAnEventFlag is false"); 
                    if ( this.isATourneyPAW(cellZero) ) {
                    	inAnEventFlag = true;
                    	roundAt="";
                    	t = this.initializeTourney(cellZero);
                    	System.out.println("handle like a tourney->" + cellZero);
                    	rowNumAt++;
            			/*
            			 * Traverse through tournament headers
            			 */
            			String dateCell = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String locationCell = values.get(rowNumAt).get(0).toString();
            			if ( locationCell.indexOf(LOCATION_HEADER_PAW) < 0 ) {
            				throw new Exception("Location Error at row ->" + rowNumAt + " ->" + locationCell);
            			}
            			rowNumAt++;
            			String teamStandingTitleCell = values.get(rowNumAt).get(0).toString();
            			if ( teamStandingTitleCell.indexOf(TEAM_STANDINGS_TITLE_PAW) < 0 ) {
            				throw new Exception("Team Standings Error at row ->" + rowNumAt + " ->" + teamStandingTitleCell);
            			}
            			rowNumAt++;
            			String teamStandingsCell = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String blankCellCheck = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String completeResultsLinkCell = values.get(rowNumAt).get(0).toString();
            			if ( completeResultsLinkCell.indexOf(COMLETE_TOURNAMENT_RESULTS_LINK_PAW) < 0 ) {
            				throw new Exception("Complete Results Link Error at row ->" + rowNumAt + " ->" + completeResultsLinkCell);
            			}
            			rowNumAt++;
            			String interactiveBracketCell = values.get(rowNumAt).get(0).toString();
            			if ( interactiveBracketCell.indexOf(COMLETE_INTERACTIVE_BRACKETS_LINK_PAW) < 0 ) {
            				throw new Exception("Complete Interactive Link Error at row ->" + rowNumAt + " ->" + interactiveBracketCell);
            			}
            			System.out.println("dt->" + dateCell + " lo->" + locationCell + " ts->" + teamStandingTitleCell + "ts->" + teamStandingsCell.length() + " cr->" +
            					  completeResultsLinkCell + " ->"+ interactiveBracketCell);
                    }
				} else {  // we are in an event
					//check for end of event
					if ( this.isEndOfEventPAW(cellZero)) {
						//end the event and cleanup.
						inAnEventFlag = false;
						System.out.println("AT END OF EVENT->" + cellZero);
						
						if ( year == 1) {
							theTeam.addPrestigeLastYearTournament(t);
						} else if (year == 2 ) {
							theTeam.addPrestige2YearsAgoTournament(t);
						} else if ( year == 3 ) {
							theTeam.addPrestige3YearsAgoTournament(t);
						} else {
						   throw new ExcelExtractorException(" Prestige Year " + year + " is not acceptable!", rowNumAt);
						}
					} else if ( this.isATourneyRoundHeaderPAW(cellZero)) {
						roundAt = cellZero;
						System.out.println("Tourney Round Header->" + cellZero);
					} else if ( this.isABoutRowPAW(cellZero)) {
						Bout b = this.parseBoutPAW(cellZero,theTeam.getTeamName());
						b.setRound(roundAt);
						System.out.println("THEBOUT->" + b);
						t.addBout(b);
					}
				}
				rowNumAt++;
			}
		}
		syncPrestige(theTeam,year);
		return theTeam;
	}
	public Team extractTeam() throws Exception {

        Team theTeam = new Team();
        verboseMessage("Starting..."); // Display the string.
		verboseMessage("Working with file <" + this.getSheetId() + "> team <" + this.getTeam() + ">"); 
		  
		theTeam.setTeamName(team);

		/*
		 * Process last year roster first.
		*/
		theTeam = this.extractLastYearRoster(theTeam); //This gets core roster from Track
		theTeam = this.extractLastYearRosterPAW(theTeam); //this gets records from PA-Wrestling
		  
		/*
		* then process the roster.
		*/
		theTeam = this.extractRoster(theTeam);

		/*
		 * Process Weigh In History.
		*/
		theTeam = extractWeighInHistory(theTeam);
	
		/*
		 * This is the processing of the sheet that has dual and tourney results for a team on it.
		 */		   
	
		theTeam = extractResults(theTeam);
		theTeam = extractResultsPAW(theTeam);

		theTeam.syncWithLastYearRoster();
		theTeam.buildAllBoutsLookup();

		/*
		 * Process Last Year Prestige.
		*/
		theTeam = extractPrestige(theTeam,1);

		

		theTeam = extractPrestige(theTeam,2);
	
		theTeam = extractPrestige(theTeam,3);
		
		theTeam = extractLastYearResults(theTeam);
		theTeam = extractLastYearResultsPAW(theTeam);

		
		return theTeam;
		
	}
	public Team extractTeamSeedingOnly() throws Exception {

        Team theTeam = new Team();
        verboseMessage("Starting..."); // Display the string.
		verboseMessage("Working with file <" + this.getSheetId() + "> team <" + this.getTeam() + ">"); 
		  
		theTeam.setTeamName(team);

		/*
		* then process the roster.
		*/
		theTeam = this.extractRoster(theTeam);


		/*
		 * This is the processing of the sheet that has dual and tourney results for a team on it.
		 */		   
	
		theTeam = extractResults(theTeam);
		theTeam = extractResultsPAW(theTeam);

		theTeam.buildAllBoutsLookup();

		
		return theTeam;
		
	}
	
    public Team extractLastYearResults(Team theTeam) throws Exception {
		/*
		 * This is the processing of the sheet that has dual and tourney results for a team on it.
		 */		   
		rowNumAt=0;
		
		String range = SHEET_LAST_YEAR_RESULTS + "!A:E";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null || values.size() == 0 ) {
			return theTeam;
		}

		/*
		 * This while loop will process chunks of the results.  This is why the rowAt is not incremented
		 * in the main line of a for loop.
		 */
		boolean inAnEventFlag = false;   /* this flag tells me if we are processing an event */
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("PROCESSING ROW ...");
			  
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt.size() == 0 ) {
				/* Skip empty rows */
				verboseMessage(" empty row. ");
				rowNumAt++;
			} else {
				/* Check and See if we are at a new event. */
				if ( inAnEventFlag == false ) {
                    verboseMessage("InAnEventFlag is false"); 
					if ( ! firstColOnlyContent(rowAt) ) {
						if ( garbageRecord(rowAt) ) {
						} else {
//							throw new ExcelExtractorException("Something weird PhysicalNumberOfCells is <" + rowAt.size() + "> expecting 0",rowNumAt);
							verboseMessage("Skipping - Something weird PhysicalNumberOfCells is <" + rowAt.size() + "> expecting 0");
						}	
					} else {
						String cellZero = rowAt.get(0).toString();
						if ( isMatchHeaderToken(rowAt) ) {
							throw new ExcelExtractorException("Something weird",rowNumAt);
						} else if ( cellZero.startsWith(OFFICIAL_TOKEN) ) {
							verboseMessage("Skip row, it is a lingering Official row from dual.");
						} else if ( cellZero.startsWith(WINNING_TEAM_TOKEN) ) {
							verboseMessage("Skip row, winning team footer.");
						} else if ( cellZero.startsWith(CLICK_HERE_TOKEN) ) {
							verboseMessage("Skip row, click here row found.");
						} else {
						  /* 
						   * We are at a new event.  Next step is to see if it is a tournament or a dual.
						   */
						  String eventString = cellZero;
					      verboseMessage(" is a match <" + eventString + ">");
						  inAnEventFlag = true;
						  /*
						   *  Check to see if it is a dual
						   */
						   if ( this.isADual(eventString) ) {
							   verboseMessage(" and dual confirmed. ");
							   DualMeet d = this.initializeDual(eventString);
							   rowNumAt++;
							   /* This code makes sure the next 6 records are of dual format. 
							    * It will throw an exception if not.
								*/
							   this.processDualHeaderRows(values);
							   
							   verboseMessage("----- Dual:" + d );
							   /*
							    * Now we process the dual itself.
							    */
							   int addRow = this.processDualMatches(d,values);
							   rowNumAt += addRow;
							   verboseMessage("rowNumAt now " + rowNumAt);
							   /* look for trailer record. */
							   rowAt = values.get(rowNumAt);
							   if (rowAt != null) {
								   String c = rowAt.get(0).toString();
								   if ( c.equals(DUAL_FOOTER_USP)) {
									  verboseMessage("At Unsportsmanlike point");
									  rowNumAt++;
									  rowAt=values.get(rowNumAt);
									  c = rowAt.get(0).toString();

								   }
								   if ( c.equals(DUAL_FOOTER_TOKEN) ) {
									   verboseMessage("At Dual Footer row " );
								   } else {
									   rowNumAt--;
								   }
							   }
							   theTeam.addLYDualMeet(d);
							   inAnEventFlag=false;
						   } 
						   /*
						    * If it is not a dual, check to see if it is a tournament.
						    */
						    else if ( isATourney(eventString) ) {
								Tournament t = initializeTourney(eventString);
								verboseMessage(" and a tourney confirmed. ");
								 /* This code makes sure the next 6 records are of dual format. 
							    * It will throw an exception if not.
								*/
							   int addRow = this.processTourneyHeaderRows(values);
							   rowNumAt += addRow; 
							   verboseMessage("----- Tourney:" + t);
							    /*
							    * Now we process the tourney itself.
							    */
							   addRow = this.processTourneyMatches(t,values);
							   rowNumAt += addRow;
							   verboseMessage("rowNumAt now " + rowNumAt);
							   theTeam.addLYTournament(t);
							   inAnEventFlag=false;
						    }
						   /* 
						    * Something went wrong, throw an exception....
							*/
							else {
								throw new ExcelExtractorException("Can't determine if dual or tourney. ",rowNumAt);
						    }
						}
					}	
					rowNumAt++;
				} else {   /*here we are already in an event */
					if ( isMatchHeaderToken(rowAt) ){
						verboseMessage(" is a match token") ;
					} else {
						verboseMessage(" is not a match token");
				    }
					rowNumAt++;
				}
			}
		}
		return theTeam;
	}
    public Bout parseBoutPAW(String rawBout, String theTeamName) throws Exception{
    	System.out.println("ParseBoutPAW->" + rawBout);
    	String[] tokens = rawBout.split(" - ");
    	int w = Integer.parseInt(tokens[0]);
    	String rest=tokens[1];
    	boolean itSplit = false;
    	WrestlingLanguage.MatchResultType winType=null;
    	String[] restTokens = rest.split(PAHSGoogleSheetsExtractor.MAJOR_DECISION_PAW);
    	if ( restTokens.length > 1 ) {
			winType=WrestlingLanguage.MatchResultType.MD;
    	  itSplit=true;
    	}
    	if ( ! itSplit ) {
    		restTokens = rest.split(PAHSGoogleSheetsExtractor.REG_DECISION_PAW);
    		if ( restTokens.length > 1 ) {
    			winType=WrestlingLanguage.MatchResultType.DEC;;
    			itSplit=true;
    		}
    	}
    	if ( ! itSplit ) {
    		restTokens = rest.split(PAHSGoogleSheetsExtractor.TECH_FALL_PAW);
    		if ( restTokens.length > 1 ) {
    			winType=WrestlingLanguage.MatchResultType.TECH;;
   				itSplit = true;
    		}
    	}
    	if ( ! itSplit ) {
    		restTokens = rest.split(PAHSGoogleSheetsExtractor.PIN_PAW);
    		if ( restTokens.length > 1 ) {
    			winType=WrestlingLanguage.MatchResultType.FALL;;
    			itSplit = true;
    		}    	
    	}
    	if ( ! itSplit ) {
    		restTokens = rest.split(PAHSGoogleSheetsExtractor.INJ_DEFAULT_PAW);
			winType=WrestlingLanguage.MatchResultType.INJ;
    		if ( restTokens.length > 1 ) {
    			itSplit = true;
    		}
    	}
    	if ( ! itSplit ) {
    		restTokens = rest.split(PAHSGoogleSheetsExtractor.FORFEIT_PAW);
			winType=WrestlingLanguage.MatchResultType.FFT;
    		if ( restTokens.length > 1 ) {
    			itSplit = true;
    		}
    	}
    	if ( ! itSplit ) {
    		restTokens = rest.split(PAHSGoogleSheetsExtractor.DISQ_PAW);
			winType=WrestlingLanguage.MatchResultType.DQ;
    		if ( restTokens.length > 1 ) {
    			itSplit = true;
    		}
    	}
    	if ( ! itSplit ) {
    		System.out.println("restTokens->" + restTokens[0] + " ->" + restTokens[1]);
    		throw new Exception("Split failed->" + rawBout);
    	}
    	String winner=restTokens[0];
    	String loser = restTokens[1];
    	String score = "";
    	if ( winType != WrestlingLanguage.MatchResultType.INJ && winType != WrestlingLanguage.MatchResultType.FFT) {
    		System.out.println( "splitting->" + restTokens[1]);    		
//		String[] resultTokens=restTokens[1].split(", ");
    		int ii = restTokens[1].lastIndexOf(", "); 
    		String[] resultTokens =  {restTokens[1].substring(0, ii), restTokens[1].substring(ii+1)};
    		loser=resultTokens[0];
    		score = resultTokens[1];
    	}
    	int tWI = winner.indexOf("(");
    	int tLI = loser.indexOf("(");
    	String wTeam="";
    	String lTeam="";
    	if ( tWI >= 0 ) {
    		int rp = winner.indexOf(")");
    		String nWinner=winner.substring(0,tWI-1);
    		wTeam = winner.substring(tWI+1,rp);
    		winner = nWinner;
    	}
    	if ( tLI >= 0 ) {
    		int rp = loser.indexOf(")");
    		 String nLoser=loser.substring(0,tLI-1);
    		lTeam = loser.substring(tLI+1,rp);
    		loser = nLoser;
    	}
    		
    	System.out.println("w->" + w + " wi->" + winner + "<- wt->" + wTeam +  "<- L->" + loser + "<- lt->" + lTeam + "<- sc->" + score + " winType->" + winType);
		//build the bout.
		Bout theBout = new Bout();
		theBout.setWeight(Integer.toString(w));
		theBout.setResult(score);
				
		//if team is empty it is the main team
		if ( wTeam.length() == 0 ) {
			theBout.setWin();
			theBout.setMainName(winner);
			theBout.setMainTeam(theTeamName);
			theBout.setOpponentName(loser);
			theBout.setOpponentTeam(lTeam);
		} else if ( lTeam.length() == 0 ) {
			theBout.setLoss();
			theBout.setMainName(loser);
			theBout.setMainTeam(theTeamName);
			theBout.setOpponentName(winner);
			theBout.setOpponentTeam(wTeam);
		}
		if ( winType != null ) {
			theBout.setMatchResultType(winType);
		} else {
			throw new ExcelExtractorException( "Unknown match result type encountered... <" + rest + ">" ,rowNumAt);
		}
		return theBout;                
    }
    public boolean isEndOfEventPAW(String row) {
    	if ( row.indexOf(PAHSGoogleSheetsExtractor.END_OF_EVENT_PAW) >= 0 ) {
    		return true;
    	}
    	return false;
    }
    public Team extractLastYearResultsPAW(Team theTeam) throws Exception {
		/*
		 * This is the processing of the sheet that has dual and tourney results for a team on it.
		 */		   
		rowNumAt=0;
		
		String range = SHEET_LAST_YEAR_RESULTS_PAW + "!A:A";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null || values.size() == 0 ) {
			return theTeam;
		}

		/*
		 * This while loop will process chunks of the results.  This is why the rowAt is not incremented
		 * in the main line of a for loop.
		 */
		System.out.println("PROCESSING PAW FILE");
		boolean inAnEventFlag = false;   /* this flag tells me if we are processing an event */
		String roundAt="";
		Tournament t=null;
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("PROCESSING ROW ...");
			  
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt.size() == 0 ) {
				/* Skip empty rows */
				verboseMessage(" empty row. ");
				rowNumAt++;
			} else {
				/* Check and See if we are at a new event. */
				 String cellZero = rowAt.get(0).toString();
				if ( inAnEventFlag == false ) {
                    verboseMessage("InAnEventFlag is false"); 
                    if ( this.isATourneyPAW(cellZero) ) {
                    	inAnEventFlag = true;
                    	roundAt="";
                    	t = this.initializeTourney(cellZero);
                    	System.out.println("handle like a tourney->" + cellZero);
                    	rowNumAt++;
            			/*
            			 * Traverse through tournament headers
            			 */
            			String dateCell = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String locationCell = values.get(rowNumAt).get(0).toString();
            			if ( locationCell.indexOf(LOCATION_HEADER_PAW) < 0 ) {
            				throw new Exception("Location Error at row ->" + rowNumAt + " ->" + locationCell);
            			}
            			rowNumAt++;
            			String teamStandingTitleCell = values.get(rowNumAt).get(0).toString();
            			if ( teamStandingTitleCell.indexOf(TEAM_STANDINGS_TITLE_PAW) < 0 ) {
            				throw new Exception("Team Standings Error at row ->" + rowNumAt + " ->" + teamStandingTitleCell);
            			}
            			rowNumAt++;
            			String teamStandingsCell = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String blankCellCheck = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String completeResultsLinkCell = values.get(rowNumAt).get(0).toString();
            			if ( completeResultsLinkCell.indexOf(COMLETE_TOURNAMENT_RESULTS_LINK_PAW) < 0 ) {
            				throw new Exception("Complete Results Link Error at row ->" + rowNumAt + " ->" + completeResultsLinkCell);
            			}
            			rowNumAt++;
            			String interactiveBracketCell = values.get(rowNumAt).get(0).toString();
            			if ( interactiveBracketCell.indexOf(COMLETE_INTERACTIVE_BRACKETS_LINK_PAW) < 0 ) {
            				throw new Exception("Complete Interactive Link Error at row ->" + rowNumAt + " ->" + interactiveBracketCell);
            			}
            			System.out.println("dt->" + dateCell + " lo->" + locationCell + " ts->" + teamStandingTitleCell + "ts->" + teamStandingsCell.length() + " cr->" +
            					  completeResultsLinkCell + " ->"+ interactiveBracketCell);
                    }
                    rowNumAt++;
				} else {  // we are in an event
					//check for end of event
					if ( this.isEndOfEventPAW(cellZero)) {
						//end the event and cleanup.
						inAnEventFlag = false;
						System.out.println("AT END OF EVENT->" + cellZero);
						theTeam.addLYTournament(t); //Assumes it is a tournament.
					} else if ( this.isATourneyRoundHeaderPAW(cellZero)) {
						roundAt = cellZero;
						System.out.println("Tourney Round Header->" + cellZero);
					} else if ( this.isABoutRowPAW(cellZero)) {
						Bout b = this.parseBoutPAW(cellZero,theTeam.getTeamName());
						b.setRound(roundAt);
						System.out.println("THEBOUT->" + b);
						t.addBout(b);
						
					}
				}
				rowNumAt++;
			}
		}
		return theTeam;
	}
    public Team extractResultsPAW(Team theTeam) throws Exception {
		/*
		 * This is the processing of the sheet that has dual and tourney results for a team on it.
		 */		   
		rowNumAt=0;
		
		String range = SHEET_RESULTS_PAW + "!A:A";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null || values.size() == 0 ) {
			return theTeam;
		}

		/*
		 * This while loop will process chunks of the results.  This is why the rowAt is not incremented
		 * in the main line of a for loop.
		 */
		System.out.println("PROCESSING PAW FILE");
		boolean inAnEventFlag = false;   /* this flag tells me if we are processing an event */
		String roundAt="";
		Tournament t=null;
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("PROCESSING ROW ...");
			  
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt.size() == 0 ) {
				/* Skip empty rows */
				verboseMessage(" empty row. ");
				rowNumAt++;
			} else {
				/* Check and See if we are at a new event. */
				 String cellZero = rowAt.get(0).toString();
				if ( inAnEventFlag == false ) {
                    verboseMessage("InAnEventFlag is false"); 
                    if ( this.isATourneyPAW(cellZero) ) {
                    	inAnEventFlag = true;
                    	roundAt="";
                    	t = this.initializeTourney(cellZero);
                    	System.out.println("handle like a tourney->" + cellZero);
                    	rowNumAt++;
            			/*
            			 * Traverse through tournament headers
            			 */
            			String dateCell = values.get(rowNumAt).get(0).toString();
            			
            			rowNumAt++;
            			String locationCell = values.get(rowNumAt).get(0).toString();
            			if ( locationCell.indexOf(LOCATION_HEADER_PAW) < 0 ) {
            				throw new Exception("Location Error at row ->" + rowNumAt + " ->" + locationCell);
            			}
            			rowNumAt++;
            			String teamStandingTitleCell = values.get(rowNumAt).get(0).toString();
            			if ( teamStandingTitleCell.indexOf(TEAM_STANDINGS_TITLE_PAW) < 0 ) {
            				throw new Exception("Team Standings Error at row ->" + rowNumAt + " ->" + teamStandingTitleCell);
            			}
            			rowNumAt++;
            			String teamStandingsCell = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String blankCellCheck = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String completeResultsLinkCell = values.get(rowNumAt).get(0).toString();
            			if ( completeResultsLinkCell.indexOf(COMLETE_TOURNAMENT_RESULTS_LINK_PAW) < 0 ) {
            				throw new Exception("Complete Results Link Error at row ->" + rowNumAt + " ->" + completeResultsLinkCell);
            			}
            			rowNumAt++;
            			String interactiveBracketCell = values.get(rowNumAt).get(0).toString();
            			if ( interactiveBracketCell.indexOf(COMLETE_INTERACTIVE_BRACKETS_LINK_PAW) < 0 ) {
            				rowNumAt--;
            			}
            			System.out.println("dt->" + dateCell + " lo->" + locationCell + " ts->" + teamStandingTitleCell + "ts->" + teamStandingsCell.length() + " cr->" +
            					  completeResultsLinkCell + " ->"+ interactiveBracketCell);
                    }
                    rowNumAt++;
				} else {  // we are in an event
					//check for end of event
					if ( this.isEndOfEventPAW(cellZero)) {
						//end the event and cleanup.
						inAnEventFlag = false;
						System.out.println("AT END OF EVENT->" + cellZero);
						theTeam.addTournament(t); //Assumes it is a tournament.
					} else if ( this.isATourneyRoundHeaderPAW(cellZero)) {
						roundAt = cellZero;
						System.out.println("Tourney Round Header->" + cellZero);
					} else if ( this.isABoutRowPAW(cellZero)) {
						Bout b = this.parseBoutPAW(cellZero,theTeam.getTeamName());
						b.setRound(roundAt);
						System.out.println("THEBOUT->" + b);
						t.addBout(b);
						
					}
				}
				rowNumAt++;
			}
		}
		return theTeam;
	}
    
    
	/*
    public static void main(String... args) throws IOException, GeneralSecurityException {
        // Build a new authorized API client service.
 
       
        GoogleSheetsExtractor gex = new GoogleSheetsExtractor("Hunterdon Central Reg",spreadsheetId);
        try {
        	Team t = gex.extractTeam();
        	GoogleSheetsWriter g = new GoogleSheetsWriter("Hunterdon Central Reg",spreadsheetId);
        	g.scanSheets();
        	System.out.println("sheetid->" + g.getSheetId("GamePlan"));
        	g.writeTeam(t,t);
        } catch ( Exception e) { 
        	 e.printStackTrace(System.out);
        }
        
    }
    */
	public Team extractSeedingPrestige2(Team theTeam) throws Exception {
		
		rowNumAt=0;
		String range = SHEET_SEEDING_PRESTIGE + "!A:E";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null  || values.size() == 0 ) {
			return theTeam;
		}
	
		/*
		 * This while loop will process chunks of the results.  This is why the rowAt is not incremented
		 * in the main line of a for loop.
		 */
		boolean inAnEventFlag = false;   /* this flag tells me if we are processing an event */

	
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("PROCESSING ROW " + rowNumAt + "...");
			  
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt.size() == 0 ) {
				/* Skip null rows */
				verboseMessage(" null row. ");
				  
				rowNumAt++;
			} else {
				/* Check and See if we are at a new event. */
				if ( inAnEventFlag == false ) {
                    verboseMessage("InAnEventFlag is false"); 
					if ( ! firstColOnlyContent(rowAt) ) {
						if ( garbageRecord(rowAt) ) {
							verboseMessage("Skipping a garbage record <" + rowNumAt + ">");
						} else {
							throw new ExcelExtractorException("Something weird PhysicalNumberOfCells is <" + rowAt.size() + "> expecting 0",rowNumAt);
						}	
					} else {
						String cellZero = rowAt.get(0).toString();
						if ( isMatchHeaderToken(rowAt) ) {
							throw new ExcelExtractorException("Something weird",rowNumAt);
						} else if ( cellZero.startsWith(OFFICIAL_TOKEN) ) {
							verboseMessage("Skip row, it is a lingering Official row from tourney.");
						} else {
						  /* 
						   * We are at a new event.  Next step is to see if it is a tournament or a dual.
						   */
						  String eventString = cellZero;
					      verboseMessage(" is a match <" + eventString + ">");
						  inAnEventFlag = true;
						   /*
						    * check to see if it is a tournament.
						    */
						    if ( isATourney(eventString) ) {
								Tournament t = initializeTourney(eventString);
								verboseMessage(" and a tourney confirmed. ");
								 /* This code makes sure the next 6 records are of dual format. 
							    * It will throw an exception if not.
								*/
							   int addRow = this.processTourneyHeaderRows(values);
							   rowNumAt += addRow; 
							   verboseMessage("----- Tourney:" + t);
							    /*
							    * Now we process the tourney itself.
							    */
							   addRow = this.processTourneyMatchesOverride(t,values,true);
							   rowNumAt += addRow;
							   verboseMessage("rowNumAt now " + rowNumAt);
							   theTeam.addPrestigeForSeeding(t);
							   /* Here I should loop through the tournament and 
							    * add to a hash table for bouts and wrestlers.
							    * Hash on Wrestler & Team.
							    */
							   List<Bout> theBouts = t.getBouts();
							   	
								Bout b1=theBouts.get(0);
								String team1=b1.getMainTeam();
								String team2=b1.getOpponentTeam();
								Bout b2=theBouts.get(1);
								String team12=b2.getMainTeam();
								String team22=b2.getOpponentTeam();
								String finalTeam=null;
								if ( team1.equals(team12) ) {
									finalTeam=team1;
								} else if ( team1.equals(team22) ) {
									finalTeam=team1;
								} else if ( team2.equals(team12)) {
									finalTeam=team2;
								} else if ( team2.equals(team22) ) {
									finalTeam=team2;
								}
								for ( int ii=0; ii < theBouts.size(); ii++ ) {
									Bout b = theBouts.get(ii);
									Wrestler w1=new Wrestler(b.getMainName(),b.getMainTeam());
									this.setPrestige(w1, b.getEvent().getEventTitle(),b.getRound(), b.getWinOrLose(),1);
									Wrestler w2=new Wrestler(b.getOpponentName(),b.getOpponentTeam());
									if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {
										this.setPrestige(w2, b.getEvent().getEventTitle(), b.getRound(),WrestlingLanguage.WinOrLose.LOSS, 1);
									} else {
										this.setPrestige(w2, b.getEvent().getEventTitle(), b.getRound(),WrestlingLanguage.WinOrLose.WIN	, 1);										
									}
									if ( w1.getTeamName().equals(finalTeam) ) {
										theTeam.addWrestlerPrestige(w1);
									} else if ( w2.getTeamName().equals(finalTeam) ) {
										theTeam.addWrestlerPrestige(w2);
									}
								}
							   
							   inAnEventFlag=false;
						    }
						   /* 
						    * Something went wrong, throw an exception....
							*/
							else {
								throw new ExcelExtractorException("Can't determine if dual or tourney. ",rowNumAt);
						    }
						}
					}	
					rowNumAt++;
				} else {   /*here we are already in an event */
					if ( isMatchHeaderToken(rowAt) ){
						verboseMessage(" is a match token") ;
					} else {
						verboseMessage(" is not a match token");
				    }
					rowNumAt++;
				}
			}
		}
		return theTeam;
	}
	public Team extractSeedingPrestige(Team theTeam) throws Exception {
		/*
		 * This is the processing of last year's prestige sheet.
		 */	
		rowNumAt=0;
		String range= SHEET_SEEDING_PRESTIGE + "!A:E";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null  || values.size() == 0 ) {
			return theTeam;
		}
//////////
		System.out.println("PROCESSING PAW FILE");
		boolean inAnEventFlag = false;   /* this flag tells me if we are processing an event */
		String roundAt="";
		Tournament t=null;
		String teamProcessing="";
		while ( rowNumAt < values.size() ) {			  
			verboseMessage("PROCESSING ROW ...");
			  
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt.size() == 0 ) {
				/* Skip empty rows */
				verboseMessage(" empty row. ");
				rowNumAt++;
			} else {
				/* Check and See if we are at a new event. */
				 String cellZero = rowAt.get(0).toString();
				if ( inAnEventFlag == false ) {
					if ( this.isATeamNameHeader(cellZero) ) {
						teamProcessing=rowAt.get(1).toString();
					} else if ( this.isATourneyPAW(cellZero) ) {
                    	inAnEventFlag = true;
                    	roundAt="";
                    	t = this.initializeTourney(cellZero);
                    	t.setMainTeam(teamProcessing);
                    	theTeam.addOpponentPrestigeTeamList(teamProcessing);
                    	System.out.println("handle like a tourney->" + cellZero);
                    	rowNumAt++;
            			/*
            			 * Traverse through tournament headers
            			 */
            			String dateCell = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String locationCell = values.get(rowNumAt).get(0).toString();
            			if ( locationCell.indexOf(LOCATION_HEADER_PAW) < 0 ) {
            				throw new Exception("Location Error at row ->" + rowNumAt + " ->" + locationCell);
            			}
            			rowNumAt++;
            			String teamStandingTitleCell = values.get(rowNumAt).get(0).toString();
            			if ( teamStandingTitleCell.indexOf(TEAM_STANDINGS_TITLE_PAW) < 0 ) {
            				throw new Exception("Team Standings Error at row ->" + rowNumAt + " ->" + teamStandingTitleCell);
            			}
            			rowNumAt++;
            			String teamStandingsCell = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String blankCellCheck = values.get(rowNumAt).get(0).toString();
            			rowNumAt++;
            			String completeResultsLinkCell = values.get(rowNumAt).get(0).toString();
            			if ( completeResultsLinkCell.indexOf(COMLETE_TOURNAMENT_RESULTS_LINK_PAW) < 0 ) {
            				throw new Exception("Complete Results Link Error at row ->" + rowNumAt + " ->" + completeResultsLinkCell);
            			}
            			rowNumAt++;
            			String interactiveBracketCell = values.get(rowNumAt).get(0).toString();
            			if ( interactiveBracketCell.indexOf(COMLETE_INTERACTIVE_BRACKETS_LINK_PAW) < 0 ) {
            				throw new Exception("Complete Interactive Link Error at row ->" + rowNumAt + " ->" + interactiveBracketCell);
            			}
            			System.out.println("dt->" + dateCell + " lo->" + locationCell + " ts->" + teamStandingTitleCell + "ts->" + teamStandingsCell.length() + " cr->" +
            					  completeResultsLinkCell + " ->"+ interactiveBracketCell);
                    }
				} else {  // we are in an event
					//check for end of event
					if ( this.isEndOfEventPAW(cellZero)) {
						//end the event and cleanup.
						inAnEventFlag = false;
						System.out.println("AT END OF EVENT->" + cellZero);	
						   theTeam.addPrestigeForSeeding(t);
						   /* Here I should loop through the tournament and 
						    * add to a hash table for bouts and wrestlers.
						    * Hash on Wrestler & Team.
						    */
						   List<Bout> theBouts = t.getBouts();
						   	
							for ( int ii=0; ii < theBouts.size(); ii++ ) {
								Bout b = theBouts.get(ii);
								
								if ( b.getMainTeam().equals(t.getMainTeam()) ) {
									Wrestler w = theTeam.getWrestlerPrestige(b.getMainName(), b.getMainTeam());
									if ( w == null ) {
										w=new Wrestler(b.getMainName(),b.getMainTeam());
									}
									this.setPrestige(w, b.getEvent().getEventTitle(),b.getRound(), b.getWinOrLose(),1);									
									//if in file, it is instate.
									w.setSeedingInState("Y");
									theTeam.addWrestlerPrestige(w);
							
								} else if ( b.getOpponentTeam().equals(t.getMainTeam()) ) {
									Wrestler w = theTeam.getWrestlerPrestige(b.getOpponentName(), b.getOpponentTeam());
									if ( w == null ) {
										w=new Wrestler(b.getOpponentName(),b.getOpponentTeam());
										w.setSeedingInState("Y");
									}
									
									if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {
										this.setPrestige(w, b.getEvent().getEventTitle(), b.getRound(),WrestlingLanguage.WinOrLose.LOSS, 1);
									} else {
										this.setPrestige(w, b.getEvent().getEventTitle(), b.getRound(),WrestlingLanguage.WinOrLose.WIN	, 1);										
									}
									theTeam.addWrestlerPrestige(w);
								}
							}
					} else if ( this.isATourneyRoundHeaderPAW(cellZero)) {
						roundAt = cellZero;
						System.out.println("Tourney Round Header->" + cellZero);
					} else if ( this.isABoutRowPAW(cellZero)) {
						Bout b = this.parseBoutPAW(cellZero,teamProcessing);
						b.setRound(roundAt);
						b.setEvent(t);
						System.out.println("THEBOUT->" + b);
						t.addBout(b);
					}
				}
				rowNumAt++;
			}
		}
		return theTeam;
	}
	public Team extractSeedingPrestigeMaster(Team theTeam) throws Exception {
		/*
		 * This is the processing of last year's prestige sheet.
		 */	
		rowNumAt=1; //skip first row, it is headers
		String range= SHEET_SEEDING_PRESTIGE_MASTER + "!A:E";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null  || values.size() == 0 ) {
			return theTeam;
		}
		System.out.println("PROCESSING SeedingPrestigeMaster");
		//Sheet should have Team,Name, Instate, Prestige, Notes
		while ( rowNumAt < values.size() ) {
			verboseMessage("PROCESSING ROW ...");
			  
			List<Object> rowAt = values.get(rowNumAt);
			if ( rowAt.size() == 0 ) {
				/* Skip empty rows */
				verboseMessage(" empty row. ");
				rowNumAt++;
			} else {
				
				String cell0 = rowAt.get(0).toString();
				String cell1="";
				String cell2="";
				String cell3="";
				String cell4="";
				if ( rowAt.size() >= 2 ) cell1 = rowAt.get(1).toString();
				if ( rowAt.size() >= 3 ) cell2 = rowAt.get(2).toString();
				if ( rowAt.size() >= 4 ) cell3 = rowAt.get(3).toString();
				if ( rowAt.size() >= 5 ) cell4 = rowAt.get(4).toString();
				Wrestler w = theTeam.getWrestlerPrestige(cell1,cell0);
				if ( w == null) {
					w=new Wrestler(cell1,cell0);
				}
				w.setSeedingInState(cell2);
				w.setMasterSeedingPrestige(cell3);
				w.setSeedingNotes(cell4);
				theTeam.addWrestlerPrestige(w);
						
				rowNumAt++;
			}
		}
		return theTeam;
	}
	public void syncSeedingPrestige(Team theTeam) {
		Hashtable<String,Wrestler> theRoster = theTeam.getRoster();
		Collection<Wrestler> wc = theRoster.values();
	   	ArrayList<Wrestler> aw = new ArrayList<Wrestler> (wc);	
	   	
		int count=0;			
		while ( aw.size() > count ) {
			Wrestler w = aw.get(count);		
			List<Bout> bouts = w.getBouts();
			if ( bouts != null ) {
				for ( int i=0; i < bouts.size(); i++ ) {
					Bout b = bouts.get(i);
					Wrestler o = theTeam.getWrestlerPrestige(b.getOpponentName(),b.getOpponentTeam());
					Integer pts=0;
					if ( o != null ) {
						pts=calculateCaliberPoints(b,o);
						b.setCaliberPoints(pts);
					};
				}
			}
			count ++;
		}
	}
	private Integer calculateCaliberPoints(Bout b,Wrestler opponent) {
			
			Integer points = 0;
			
			if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.S1st) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=50;
					} else {
						points=25;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=4;
					} else {
						points=4;
					}
				}
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.S2nd) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=48;
					} else {
						points=24;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=4;
					} else {
						points=4;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.S3rd) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=45;
					} else {
						points=23;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=4;
					} else {
						points=4;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.S4th) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=43;
					} else {
						points=22;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=4;
					} else {
						points=4;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.S5th) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=40;
					} else {
						points=20;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=4;
					} else {
						points=4;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.S6th) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=38;
					} else {
						points=19;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=4;
					} else {
						points=4;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.S7th) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=35;
					} else {
						points=18;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=4;
					} else {
						points=4;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.S8th) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=33;
					} else {
						points=17;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=4;
					} else {
						points=4;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.R1st) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=30;
					} else {
						points=8;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=3;
					} else {
						points=2;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.R2nd) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=25;
					} else {
						points=7;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=3;
					} else {
						points=2;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.R3rd) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=23;
					} else {
						points=6;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=3;
					} else {
						points=2;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.R4th) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=20;
					} else {
						points=5;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=3;
					} else {
						points=2;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.R5th) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=18;
					} else {
						points=4;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=2;
					} else {
						points=2;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.R6th) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=15;
					} else {
						points=3;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=2;
					} else {
						points=2;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.D1st) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=13;
					} else {
						points=0;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=2;
					} else {
						points=0;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.D2nd) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=8;
					} else {
						points=0;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=2;
					} else {
						points=0;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.D3rd) {
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=5;
					} else {
						points=0;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=1;
					} else {
						points=0;
					}
				}	
			} else if ( opponent.getMasterSeedingPrestige() == WrestlingLanguage.Prestige.D4th) {	
				if ( b.getWinOrLose() == WrestlingLanguage.WinOrLose.WIN ) {	
					if (opponent.getSeedingInState().equals("Y")) {
						points=3;
					} else {
						points=0;
					}
				} else { //this is a loss.
					if (opponent.getSeedingInState().equals("Y")) {
						points=1;
					} else {
						points=0;
					}
				}	
			}
			return points;
	}
	public Team extractTrackCaliberPoints(Team theTeam) throws Exception {
		
		rowNumAt=0;
		String range = SHEET_TRACK_CALIBER_POINTS + "!A:L";
		
		ValueRange response = service.spreadsheets().values()
	                .get(this.getSheetId(), range)
	                .execute();
	    List<List<Object>> values = response.getValues();
		
		if ( values == null  || values.size() == 0 ) {
			return theTeam;
		}
	
		for ( int i=0; i < values.size(); i++ ) {	
			rowNumAt=i;
			List<Object> rowAt = values.get(i);
			if ( rowAt.size() < 12 ) { //Skip rows that are not data rows.
				continue;  //skip rows that are heading data.
			} else {
				String nameCell = rowAt.get(6).toString();
				String teamCell = rowAt.get(7).toString();
				String caliberCell = rowAt.get(10).toString();
				if ( nameCell.equals("Opponent's Name")) { //skip header rows.
					continue;  //skip header rows.
				} else {
					String inState="Y";
					Boolean trackSeedingManual=false;
					String caliberPart=caliberCell;
					if ( caliberCell.contains(" - ")) {
						String parts[] = caliberCell.split(" - ");
						if ( parts[0].equals("Out of State") ) {
							inState="N";
							caliberPart=parts[1];
						} else if ( parts[0].equals("Manual" ) ) {
							trackSeedingManual=true;
							caliberPart=parts[1];
						} else {
							System.out.println("WARNING Unknown part->" + parts[0] + " In " + caliberCell);
						}
					}
					Wrestler w = theTeam.getWrestlerPrestige(nameCell,teamCell);
					if ( w != null ) {
						WrestlingLanguage.Prestige trackPrestige=null;
						if ( caliberPart.equals("State Champion") || caliberPart.equals("State 1st Place")) {
							trackPrestige=WrestlingLanguage.Prestige.S1st;
						} else if ( caliberPart.equals("State Runner-Up") || caliberPart.equals("State 2nd Place")) {
							trackPrestige=WrestlingLanguage.Prestige.S2nd;
						} else if ( caliberPart.equals("State 3rd Place")) {
							trackPrestige=WrestlingLanguage.Prestige.S3rd;
						} else if ( caliberPart.equals("State 4th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.S4th;
						} else if ( caliberPart.equals("State 5th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.S5th;
						} else if ( caliberPart.equals("State 6rd Place")) {
							trackPrestige=WrestlingLanguage.Prestige.S6th;
						} else if ( caliberPart.equals("State 7th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.S7th;
						} else if ( caliberPart.equals("State 8th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.S8th;
						} else if ( caliberPart.equals("Regional Champion") || caliberPart.equals("Reg. Champion")) {
							trackPrestige=WrestlingLanguage.Prestige.R1st;
						} else if ( caliberPart.equals("Regional Runner-Up") || caliberPart.equals("Reg. 2nd Place")) {
							trackPrestige=WrestlingLanguage.Prestige.R2nd;
						} else if ( caliberPart.equals("Regional 3rd Place") || caliberPart.equals("Reg. 3rd Place")) {
							trackPrestige=WrestlingLanguage.Prestige.R3rd;
						} else if ( caliberPart.equals("Regional 4th Place") || caliberPart.equals("Reg. 4th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.R4th;
						} else if ( caliberPart.equals("Regional 5th Place") || caliberPart.equals("Reg. 5th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.R5th;
						} else if ( caliberPart.equals("Regional 6th Place") || caliberPart.equals("Reg. 6th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.R6th;
						} else if ( caliberPart.equals("District Champion") || caliberPart.equals("District 1st Place")) {
							trackPrestige=WrestlingLanguage.Prestige.D1st;
						} else if ( caliberPart.equals("District Runner-Up") || caliberPart.equals("District 2nd Place")) {
							trackPrestige=WrestlingLanguage.Prestige.D2nd;
						} else if ( caliberPart.equals("District 3rd Place") || caliberPart.equals("Dist. 3rd Place")) {
							trackPrestige=WrestlingLanguage.Prestige.D3rd;
						} else if ( caliberPart.equals("District 4th Place") || caliberPart.equals("Dist. 4th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.D4th;
						} else if ( caliberPart.equals("District 5th Place") || caliberPart.equals("Dist. 5th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.D5th;
						} else if ( caliberPart.equals("District 6th Place") || caliberPart.equals("Dist. 6th Place")) {
							trackPrestige=WrestlingLanguage.Prestige.D6th;
						} else if ( caliberPart.equals("None") || caliberPart.equals("")) {
							trackPrestige=null;
						} else {
							System.out.println("UNKNOWN CALIBER->" + caliberPart);
						}
						System.out.println("Found->" + w  + " Caliber->" + w.getMasterSeedingPrestige() + " Track->" + caliberCell);
						if ( w.getMasterSeedingPrestige() != trackPrestige) {
							System.out.println("EXCEPTION->" + trackPrestige + " master->" + w.getMasterSeedingPrestige());
						}
					} else { //wrestler is not found
						if ( caliberCell.length() > 0 ) {
							System.out.println("NOTFOUND WITH CALIBER  name->" + nameCell + " team->" + teamCell + " caliber->" + caliberCell);
						}
					}
				}
			}
		}
		return theTeam;
	}
}